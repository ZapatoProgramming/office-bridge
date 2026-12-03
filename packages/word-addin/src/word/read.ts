import {
  BridgeError,
  mergeRuns,
  type ReadBlock,
  type ReadCell,
  type ReadParaFormat,
  type ReadRequest,
  type ReadResult,
  type Run,
} from "@office-bridge/core";
import { resolveContainer } from "./containers.js";
import { mayContainMath } from "./omml.js";
import { ooxmlParagraph, ooxmlTableCells } from "./ooxml-runs.js";
import { groupParagraphs, type ControlInfo, type ParaInfo, type Proto, type TableInfo } from "./read-model.js";
import type { WordState } from "./state.js";
import { alignFromWord } from "./style-map.js";

interface Located {
  id: string;
  proto: Proto;
}

interface ParaExtra {
  leftIndent: number;
  firstLineIndent: number;
}

/** What the second pass loaded for the blocks being returned. */
interface Loaded {
  detail: ReadRequest["detail"];
  listItems: Map<string, Word.ListItem>;
  lists: Map<string, Word.List>;
  pictures: Map<string, Word.InlinePictureCollection>;
  ooxml: Map<string, OfficeExtension.ClientResult<string>>;
  tableOoxml: Map<string, OfficeExtension.ClientResult<string>>;
  pages: Map<string, Word.PageCollection>;
  extra: Map<string, ParaExtra>;
}

export async function readBlocks(ctx: Word.RequestContext, state: WordState, req: ReadRequest): Promise<ReadResult> {
  const body = await resolveContainer(ctx, req.container);
  const paras = body.paragraphs;
  paras.load(
    "items/uniqueLocalId,items/text,items/style,items/styleBuiltIn,items/isListItem,items/tableNestingLevel,items/alignment," +
      "items/leftIndent,items/firstLineIndent",
  );
  const tables = body.tables;
  tables.load("items/values,items/headerRowCount,items/style,items/nestingLevel");
  const controls = body.contentControls;
  controls.load("items/title,items/text");
  await ctx.sync();

  const topTables = tables.items.filter((t) => t.nestingLevel === 1);
  const firsts = topTables.map((t) => {
    const p = t.getCell(0, 0).body.paragraphs.getFirst();
    p.load("uniqueLocalId");
    return p;
  });
  const ccParas = controls.items.map((c) => {
    const ps = c.paragraphs;
    ps.load("items/uniqueLocalId");
    return ps;
  });
  await ctx.sync();

  const byGuid = new Map(paras.items.map((p) => [p.uniqueLocalId, p]));
  const tableByFirst = new Map(topTables.map((t, i) => [firsts[i]!.uniqueLocalId, t]));
  const infos: ParaInfo[] = paras.items.map((p) => ({
    guid: p.uniqueLocalId,
    text: p.text,
    style: p.style,
    styleBuiltIn: String(p.styleBuiltIn),
    isListItem: p.isListItem,
    tableNestingLevel: p.tableNestingLevel,
    alignment: String(p.alignment),
  }));
  const tableInfos: TableInfo[] = topTables.map((t, i) => ({
    firstGuid: firsts[i]!.uniqueLocalId,
    values: t.values,
    headerRowCount: t.headerRowCount,
    style: t.style,
  }));
  // Only block-level controls become opaque: a control inside a sentence leaves the paragraph readable.
  const controlInfos: ControlInfo[] = controls.items.flatMap((c, i) => {
    const guids = ccParas[i]!.items.map((p) => p.uniqueLocalId);
    const joined = guids.map((g) => byGuid.get(g)?.text ?? "").join("\n");
    const inTable = guids.some((g) => (byGuid.get(g)?.tableNestingLevel ?? 0) > 0);
    return !inTable && guids.length && norm(joined) === norm(c.text) ? [{ guids, title: c.title, text: c.text }] : [];
  });

  const located: Located[] = groupParagraphs(infos, tableInfos, controlInfos).map((proto) => ({
    proto,
    id:
      proto.kind === "table"
        ? state.aliases.aliasFor(proto.table.firstGuid, "t")
        : state.aliases.aliasFor(proto.kind === "para" ? proto.para.guid : proto.guid, "p"),
  }));

  let start = 0;
  let end = located.length;
  if (req.from !== undefined) {
    start = located.findIndex((l) => l.id === req.from);
    if (start < 0) throw notHere(req.from, req.container);
  }
  if (req.to !== undefined) {
    const idx = located.findIndex((l) => l.id === req.to);
    if (idx < 0) throw notHere(req.to, req.container);
    end = idx + 1;
  }
  let window = located.slice(start, end);
  if (req.detail === "outline") window = window.filter((l) => l.proto.kind === "para" && l.proto.type === "heading");
  const page = window.slice(0, req.limit);
  const nextBlock = window[req.limit];

  // Second pass, only for what we return: list levels, pictures, equations, formatting, pages.
  const loaded: Loaded = {
    detail: req.detail,
    listItems: new Map(),
    lists: new Map(),
    pictures: new Map(),
    ooxml: new Map(),
    tableOoxml: new Map(),
    pages: new Map(),
    extra: new Map(),
  };
  for (const { proto } of page) {
    if (proto.kind === "table") {
      const table = tableByFirst.get(proto.table.firstGuid)!;
      const hasMath = proto.table.values.some((row) => row.some(mayContainMath));
      if (req.detail === "full" || hasMath) loaded.tableOoxml.set(proto.table.firstGuid, table.getRange("Whole").getOoxml());
      if (req.pages) loadPages(loaded, proto.table.firstGuid, table.getRange("Whole"));
      continue;
    }
    const guid = proto.kind === "para" ? proto.para.guid : proto.guid;
    const para = byGuid.get(guid);
    if (!para) continue;
    if (req.pages) loadPages(loaded, guid, para.getRange("Whole"));
    if (proto.kind !== "para") continue;
    loaded.extra.set(guid, { leftIndent: para.leftIndent, firstLineIndent: para.firstLineIndent });
    if (proto.type === "list_item") {
      const li = para.listItemOrNullObject;
      li.load("level,listString");
      loaded.listItems.set(guid, li);
      const list = para.listOrNullObject;
      list.load("id");
      loaded.lists.set(guid, list);
    }
    if (proto.para.text.trim() === "") {
      const pics = para.inlinePictures;
      pics.load("items/altTextDescription,items/width");
      loaded.pictures.set(guid, pics);
    }
    const wantsOoxml = req.detail === "full" ? proto.para.text.trim() !== "" : mayContainMath(proto.para.text);
    if (wantsOoxml) loaded.ooxml.set(guid, para.getOoxml());
  }
  const pending =
    loaded.listItems.size || loaded.pictures.size || loaded.ooxml.size || loaded.tableOoxml.size || loaded.pages.size;
  if (pending) await ctx.sync();

  const blocks: ReadBlock[] = page.map(({ id, proto }) => {
    const block = toBlock(id, proto, loaded);
    const guid = proto.kind === "table" ? proto.table.firstGuid : proto.kind === "para" ? proto.para.guid : proto.guid;
    const pages = loaded.pages.get(guid);
    if (pages && pages.items.length) block.page = pages.items[0]!.index;
    return block;
  });
  if (req.mark_seen !== false) {
    state.tracker.agentSaw(
      page.map(({ proto }) => (proto.kind === "table" ? proto.table.firstGuid : proto.kind === "para" ? proto.para.guid : proto.guid)),
      Date.now(),
    );
  }

  const result: ReadResult = { container: req.container, detail: req.detail, blocks };
  if (nextBlock) result.next = nextBlock.id;
  return result;
}

function loadPages(loaded: Loaded, guid: string, range: Word.Range): void {
  const pages = range.pages;
  pages.load("items/index");
  loaded.pages.set(guid, pages);
}

function toBlock(id: string, proto: Proto, loaded: Loaded): ReadBlock {
  if (proto.kind === "table") {
    const ox = loaded.tableOoxml.get(proto.table.firstGuid);
    return {
      id,
      type: "table",
      style: proto.table.style,
      header_rows: proto.table.headerRowCount,
      rows: tableRows(proto.table.values, ox?.value, loaded.detail === "full"),
    };
  }
  if (proto.kind === "opaque") return { id, type: "opaque", kind: proto.opaqueKind, summary: proto.summary };

  if (proto.type === "page_break") return { id, type: "page_break" };
  const p = proto.para;
  const align = alignFromWord(p.alignment);
  const pics = loaded.pictures.get(p.guid);
  if (pics && pics.items.length > 0) {
    const pic = pics.items[0]!;
    const img: ReadBlock = { id, type: "image", width_pt: Math.round(pic.width) };
    if (pic.altTextDescription) img.alt_text = pic.altTextDescription;
    if (align && align !== "left") img.align = align;
    return img;
  }

  const ox = loaded.ooxml.get(p.guid);
  const parsed = ox ? ooxmlParagraph(ox.value) : undefined;
  if (parsed?.equation) {
    const eq: ReadBlock = { id, type: "equation", latex: parsed.equation.latex };
    if (parsed.equation.align) eq.align = parsed.equation.align;
    return eq;
  }
  const content = contentOf(p.text, parsed?.runs, loaded.detail === "full");
  const fmt = paraFormat(align, loaded.extra.get(p.guid), loaded.detail === "full");
  if (proto.type === "heading") return { id, type: "heading", level: proto.level ?? 1, style: p.style, ...content, ...fmt };
  if (proto.type === "list_item") {
    const li = loaded.listItems.get(p.guid);
    const list = loaded.lists.get(p.guid);
    const marker = li && !li.isNullObject ? li.listString : "";
    const item: ReadBlock = {
      id,
      type: "list_item",
      kind: /[A-Za-z0-9]/.test(marker) ? "number" : "bullet",
      level: li && !li.isNullObject ? li.level : 0,
      style: p.style,
      ...content,
      ...fmt,
    };
    if (list && !list.isNullObject) item.list_id = list.id;
    return item;
  }
  const block: ReadBlock = { id, type: "paragraph", style: p.style, ...content, ...fmt };
  // Paragraph alignment has always been reported, at every detail level.
  if (align && align !== "left") block.align = align;
  return block;
}

/** Alignment of headings and list items, and indents, only in detail full; only what isn't the default. */
function paraFormat(align: ReturnType<typeof alignFromWord>, extra: ParaExtra | undefined, full: boolean): ReadParaFormat {
  if (!full) return {};
  const out: ReadParaFormat = {};
  if (align && align !== "left") out.align = align;
  if (extra) {
    const left = round(extra.leftIndent);
    const first = round(extra.firstLineIndent);
    if (left) out.indent_left = left;
    if (first) out.indent_first_line = first;
  }
  return out;
}

function round(n: number | undefined): number {
  return n ? Math.round(n * 10) / 10 : 0;
}

/**
 * Uniform formatting reads as plain text; only real inline formatting comes back as runs. Equations
 * always come back as runs (math: true), with the rest as plain text unless detail is full.
 */
function contentOf(text: string, runs: Run[] | undefined, full: boolean): { text: string } | { runs: Run[] } {
  if (!runs) return { text };
  const hasMath = runs.some((r) => r.math);
  if (!full) {
    if (!hasMath) return { text };
    return { runs: mergeRuns(runs.map((r) => (r.math ? { text: r.text, math: true } : { text: r.text }))) };
  }
  const formatted = runs.some((r) => Object.keys(r).length > 1);
  return formatted ? { runs } : { text };
}

/** Cell text from Word's values; OOXML adds equations (always) and formatting (detail full). */
export function tableRows(values: string[][], ooxml: string | undefined, full: boolean): ReadCell[][] {
  const plain = values.map((row) => row.map((text) => ({ text })));
  if (!ooxml) return plain;
  const cells = ooxmlTableCells(ooxml);
  // Merged cells make the OOXML grid differ from values: keep plain text then.
  const sameShape = cells.length === values.length && cells.every((row, r) => row.length === values[r]!.length);
  if (!sameShape) return plain;
  return cells.map((row, r) =>
    row.map((cell, c) => {
      const hasMath = cell.runs?.some((x) => x.math) ?? false;
      if (!full) {
        if (!hasMath) return { text: values[r]![c]! };
        return { text: cell.text, runs: mergeRuns(cell.runs!.map((x) => (x.math ? { text: x.text, math: true } : { text: x.text }))) };
      }
      return hasMath ? cell : { ...cell, text: values[r]![c]! };
    }),
  );
}

function norm(s: string): string {
  return s.replace(/\s+/g, " ").trim();
}

function notHere(id: string, container: string): BridgeError {
  return new BridgeError("BLOCK_NOT_FOUND", `${id} is not a block of ${container} (or it was removed).`);
}
