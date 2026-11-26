import { BridgeError, type ReadBlock, type ReadRequest, type ReadResult, type Run } from "@office-bridge/core";
import { resolveContainer } from "./containers.js";
import { ooxmlToRuns } from "./ooxml-runs.js";
import { groupParagraphs, type ControlInfo, type ParaInfo, type Proto, type TableInfo } from "./read-model.js";
import type { WordState } from "./state.js";
import { alignFromWord } from "./style-map.js";

interface Located {
  id: string;
  proto: Proto;
}

export async function readBlocks(ctx: Word.RequestContext, state: WordState, req: ReadRequest): Promise<ReadResult> {
  const body = await resolveContainer(ctx, req.container);
  const paras = body.paragraphs;
  paras.load(
    "items/uniqueLocalId,items/text,items/style,items/styleBuiltIn,items/isListItem,items/tableNestingLevel,items/alignment",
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

  // Second pass, only for what we return: list levels, pictures, inline formatting.
  const listItems = new Map<string, Word.ListItem>();
  const pictures = new Map<string, Word.InlinePictureCollection>();
  const ooxml = new Map<string, OfficeExtension.ClientResult<string>>();
  for (const { proto } of page) {
    if (proto.kind !== "para") continue;
    const para = byGuid.get(proto.para.guid)!;
    if (proto.type === "list_item") {
      const li = para.listItemOrNullObject;
      li.load("level,listString");
      listItems.set(proto.para.guid, li);
    }
    if (proto.para.text.trim() === "") {
      const pics = para.inlinePictures;
      pics.load("items/altTextDescription,items/width");
      pictures.set(proto.para.guid, pics);
    }
    if (req.detail === "full" && proto.para.text.trim() !== "") ooxml.set(proto.para.guid, para.getOoxml());
  }
  if (listItems.size || pictures.size || ooxml.size) await ctx.sync();

  const blocks: ReadBlock[] = page.map(({ id, proto }) => toBlock(id, proto, listItems, pictures, ooxml));
  state.tracker.agentSaw(
    page.map(({ proto }) => (proto.kind === "table" ? proto.table.firstGuid : proto.kind === "para" ? proto.para.guid : proto.guid)),
    Date.now(),
  );

  const result: ReadResult = { container: req.container, detail: req.detail, blocks };
  if (nextBlock) result.next = nextBlock.id;
  return result;
}

function toBlock(
  id: string,
  proto: Proto,
  listItems: Map<string, Word.ListItem>,
  pictures: Map<string, Word.InlinePictureCollection>,
  ooxml: Map<string, OfficeExtension.ClientResult<string>>,
): ReadBlock {
  if (proto.kind === "table") {
    return {
      id,
      type: "table",
      style: proto.table.style,
      header_rows: proto.table.headerRowCount,
      rows: proto.table.values.map((row) => row.map((text) => ({ text }))),
    };
  }
  if (proto.kind === "opaque") return { id, type: "opaque", kind: proto.opaqueKind, summary: proto.summary };

  if (proto.type === "page_break") return { id, type: "page_break" };
  const p = proto.para;
  const pics = pictures.get(p.guid);
  if (pics && pics.items.length > 0) {
    const pic = pics.items[0]!;
    const img: ReadBlock = { id, type: "image", width_pt: Math.round(pic.width) };
    if (pic.altTextDescription) img.alt_text = pic.altTextDescription;
    return img;
  }

  const content = contentOf(p.text, ooxml.get(p.guid));
  if (proto.type === "heading") return { id, type: "heading", level: proto.level ?? 1, style: p.style, ...content };
  if (proto.type === "list_item") {
    const li = listItems.get(p.guid);
    const marker = li && !li.isNullObject ? li.listString : "";
    return {
      id,
      type: "list_item",
      kind: /[A-Za-z0-9]/.test(marker) ? "number" : "bullet",
      level: li && !li.isNullObject ? li.level : 0,
      style: p.style,
      ...content,
    };
  }
  const block: ReadBlock = { id, type: "paragraph", style: p.style, ...content };
  const align = alignFromWord(p.alignment);
  if (align && align !== "left") block.align = align;
  return block;
}

/** Uniform formatting reads as plain text; only real inline formatting comes back as runs. */
function contentOf(text: string, ox: OfficeExtension.ClientResult<string> | undefined): { text: string } | { runs: Run[] } {
  if (!ox) return { text };
  const runs = ooxmlToRuns(ox.value);
  const formatted = runs.some((r) => Object.keys(r).length > 1);
  return formatted ? { runs } : { text };
}

function norm(s: string): string {
  return s.replace(/\s+/g, " ").trim();
}

function notHere(id: string, container: string): BridgeError {
  return new BridgeError("BLOCK_NOT_FOUND", `${id} is not a block of ${container} (or it was removed).`);
}

