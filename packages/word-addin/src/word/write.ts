import {
  BridgeError,
  contentToRuns,
  displayParagraphXml,
  latexToOmml,
  normalizeOmml,
  ooxmlPackage,
  type Cell,
  type Run,
  type WriteBlock,
} from "@office-bridge/core";
import { listStep, type ListKind } from "./list-step.js";
import { alignmentOf, applyStyle, fontProps, headingBuiltIn } from "./style-map.js";
import { isAddedTrailing } from "./trailing.js";

export type InsertPoint =
  | { kind: "para"; para: Word.Paragraph; where: "Before" | "After" }
  | { kind: "table"; table: Word.Table; where: "Before" | "After" }
  | { kind: "body"; body: Word.Body; where: "Start" | "End"; reuse?: Word.Paragraph }
  /**
   * An empty paragraph right after a table or page break (one Word added, or ours after a table):
   * the next block goes into it.
   */
  | { kind: "into"; para: Word.Paragraph; afterTable: boolean };

export type Created = { kind: "p"; para: Word.Paragraph } | { kind: "t"; table: Word.Table; first: Word.Paragraph };

/** Continue a list across consecutive list_item blocks (and from an anchor that is itself a list item). */
export interface ListContext {
  listId?: number;
  kind?: "bullet" | "number";
  levelsSet: Set<number>;
}

export interface WriteEnv {
  /** Word can drop direct character formatting (font.reset), WordApiDesktop 1.3. */
  fontReset: boolean;
  /** The paragraph behind a block id the agent named (continue_list). */
  paragraphOf(alias: string): Word.Paragraph | undefined;
}

/**
 * Inserts blocks in order at a point; each next block goes right after the previous one.
 * Returns the created blocks with uniqueLocalId loaded.
 */
export async function insertBlocks(
  ctx: Word.RequestContext,
  point: InsertPoint,
  blocks: readonly WriteBlock[],
  list: ListContext,
  env: WriteEnv,
): Promise<Created[]> {
  const created: Created[] = [];
  const plainParas: Word.Paragraph[] = [];
  let at: InsertPoint = point;

  for (const [index, block] of blocks.entries()) {
    if (block.type === "table") {
      at = await insertTableAt(ctx, at, block, created, env);
      list.listId = undefined;
      continue;
    }

    const para = newParagraph(at);
    at = { kind: "para", para, where: "After" };
    created.push({ kind: "p", para });

    switch (block.type) {
      case "heading":
        if (block.style) applyStyle(para, block.style);
        else para.styleBuiltIn = headingBuiltIn(block.level) as Word.BuiltInStyleName;
        clearDirectFormatting(para, env);
        writeRuns(para, contentToRuns(block));
        plainParas.push(para);
        list.listId = undefined;
        break;
      case "paragraph":
        if (block.style) applyStyle(para, block.style);
        else para.styleBuiltIn = Word.BuiltInStyleName.normal;
        if (block.align) para.alignment = alignmentOf(block.align);
        clearDirectFormatting(para, env);
        writeRuns(para, contentToRuns(block));
        plainParas.push(para);
        list.listId = undefined;
        break;
      case "image": {
        para.styleBuiltIn = Word.BuiltInStyleName.normal;
        if (block.align) para.alignment = alignmentOf(block.align);
        clearDirectFormatting(para, env);
        const source = block.source as { base64: string };
        const pic = para.insertInlinePictureFromBase64(source.base64, "Start");
        pic.altTextDescription = block.alt_text;
        if (block.width_pt) {
          pic.lockAspectRatio = true;
          pic.width = block.width_pt;
        }
        plainParas.push(para);
        list.listId = undefined;
        break;
      }
      case "equation": {
        // Inserted into a paragraph, Word drops the equation's justification: it goes in as a whole
        // paragraph before the one just made, which then holds the next block (or goes, as after a
        // table). Word for Mac may point that paragraph's proxy elsewhere after: reach it by id.
        para.styleBuiltIn = Word.BuiltInStyleName.normal;
        clearDirectFormatting(para, env);
        para.load("uniqueLocalId");
        await ctx.sync();
        const holderId = para.uniqueLocalId;
        const omml = block.latex !== undefined ? latexToOmml(block.latex) : normalizeOmml(block.omml!);
        // A lone paragraph would go in inline, into the holder; an empty one after it merges there
        // instead, and the equation stays a paragraph of its own.
        const xml = ooxmlPackage(`${displayParagraphXml(omml, block.align ?? "center")}<w:p/>`);
        const equation = para.getRange("Whole").insertOoxml(xml, "Before").paragraphs.getFirst();
        created[created.length - 1] = { kind: "p", para: equation };
        at = { kind: "into", para: ctx.document.getParagraphByUniqueLocalId(holderId), afterTable: false };
        plainParas.push(equation);
        list.listId = undefined;
        break;
      }
      case "page_break": {
        para.styleBuiltIn = Word.BuiltInStyleName.normal;
        clearDirectFormatting(para, env);
        const before = para.getNextOrNullObject();
        before.load("uniqueLocalId");
        await ctx.sync();
        const nextBefore = before.isNullObject ? null : before.uniqueLocalId;
        para.getRange("Content").insertBreak(Word.BreakType.page, "Before");
        const after = para.getNextOrNullObject();
        after.load("uniqueLocalId,text");
        await ctx.sync();
        if (!after.isNullObject && isAddedTrailing({ nextBefore, after: { id: after.uniqueLocalId, text: after.text } })) {
          at = { kind: "into", para: after, afterTable: false };
        }
        plainParas.push(para);
        list.listId = undefined;
        break;
      }
      case "list_item":
        await makeListItem(ctx, para, block, list, index === 0, env);
        clearDirectFormatting(para, env);
        writeRuns(para, contentToRuns(block));
        break;
    }
  }

  if (at.kind === "into") {
    // Nothing went into the empty paragraph after the last table or break. It stays when it ends the
    // container (Word needs it) or separates the table from a following one (they would merge);
    // as a plain paragraph rather than a copy of the anchor. Otherwise it goes.
    const next = at.para.getNextOrNullObject();
    next.load("uniqueLocalId,tableNestingLevel");
    await ctx.sync();
    if (next.isNullObject || (at.afterTable && next.tableNestingLevel > 0)) {
      // Reported as created, so undo removes it along with the table or break before it.
      at.para.styleBuiltIn = Word.BuiltInStyleName.normal;
      clearDirectFormatting(at.para, env);
      plainParas.push(at.para);
      created.push({ kind: "p", para: at.para });
    } else at.para.delete();
  }

  // New paragraphs inherit list membership from a list-item anchor; non-list blocks must leave it.
  for (const p of plainParas) p.load("isListItem");
  for (const c of created) (c.kind === "p" ? c.para : c.first).load("uniqueLocalId");
  await ctx.sync();
  let detached = false;
  for (const p of plainParas) {
    if (p.isListItem) {
      p.detachFromList();
      detached = true;
    }
  }
  if (detached) await ctx.sync();
  return created;
}

/**
 * A new paragraph takes the paragraph mark of its anchor, with any direct formatting on it (a yellow
 * highlight, bold): drop that, so it shows only its style and what the block asks for.
 */
function clearDirectFormatting(para: Word.Paragraph, env: WriteEnv): void {
  const font = para.getRange("Whole").font;
  if (env.fontReset) font.reset();
  // reset() leaves the highlight on Word for Mac.
  font.highlightColor = null as unknown as string;
}

function newParagraph(at: InsertPoint): Word.Paragraph {
  switch (at.kind) {
    case "into":
      return at.para;
    case "para":
      return at.para.insertParagraph("", at.where);
    case "table":
      return at.table.insertParagraph("", at.where);
    case "body":
      if (at.reuse) {
        const p = at.reuse;
        delete at.reuse;
        return p;
      }
      return at.body.insertParagraph("", at.where);
  }
}

/**
 * Adjacent tables merge in Word. A table goes in before a fresh empty paragraph (P) at the insertion
 * point, so a paragraph always follows it, and the next block is written into P. When a table already
 * ends right before P, an empty paragraph stays between them.
 */
async function insertTableAt(
  ctx: Word.RequestContext,
  at: InsertPoint,
  block: Extract<WriteBlock, { type: "table" }>,
  created: Created[],
  env: WriteEnv,
): Promise<InsertPoint> {
  const holder = newParagraph(at);
  const prev = holder.getPreviousOrNullObject();
  prev.load("tableNestingLevel");
  await ctx.sync();
  if (!prev.isNullObject && prev.tableNestingLevel > 0) {
    const spacer = holder.insertParagraph("", "Before");
    spacer.styleBuiltIn = Word.BuiltInStyleName.normal;
    clearDirectFormatting(spacer, env);
    created.push({ kind: "p", para: spacer });
  }
  const { table, first } = insertTable(holder, block, env);
  created.push({ kind: "t", table, first });
  return { kind: "into", para: holder, afterTable: true };
}

function insertTable(
  holder: Word.Paragraph,
  block: Extract<WriteBlock, { type: "table" }>,
  env: WriteEnv,
): { table: Word.Table; first: Word.Paragraph } {
  const rows = block.rows.length;
  const cols = Math.max(...block.rows.map((r) => r.length));
  const values = block.rows.map((r) => Array.from({ length: cols }, (_, c) => plainText(r[c])));
  const table = holder.insertTable(rows, cols, "Before", values);
  if (env.fontReset) table.getRange("Whole").font.reset();

  if (block.header_rows) table.headerRowCount = block.header_rows;
  if (block.style) applyStyle(table, block.style);
  block.widths?.forEach((w, c) => {
    if (c < cols) table.getCell(0, c).columnWidth = w;
  });
  block.rows.forEach((row, ri) =>
    row.forEach((cell, ci) => {
      const formatted = hasFormatting(cell);
      if (!cell.fill && !cell.align && !formatted) return;
      const tc = table.getCell(ri, ci);
      if (cell.fill) tc.shadingColor = cell.fill.startsWith("#") ? cell.fill : `#${cell.fill}`;
      if (cell.align) tc.horizontalAlignment = alignmentOf(cell.align);
      if (formatted) {
        const p = tc.body.paragraphs.getFirst();
        p.getRange("Content").delete();
        writeRuns(p, contentToRuns(cell));
      }
    }),
  );
  const first = table.getCell(0, 0).body.paragraphs.getFirst();
  return { table, first };
}

async function makeListItem(
  ctx: Word.RequestContext,
  para: Word.Paragraph,
  block: Extract<WriteBlock, { type: "list_item" }>,
  list: ListContext,
  first: boolean,
  env: WriteEnv,
): Promise<void> {
  // The style goes first and the list on top of it, so the item stays in the list.
  if (block.style) applyStyle(para, block.style);
  para.load("isListItem");

  if (block.continue_list !== undefined) {
    const target = env.paragraphOf(block.continue_list);
    const targetList = target?.listOrNullObject;
    targetList?.load("id");
    target?.load("style");
    await ctx.sync();
    if (!targetList || targetList.isNullObject) {
      throw new BridgeError("INVALID_OP", `continue_list: ${block.continue_list} is not a list item.`, {
        hint: "Pass the id of an item of the list to continue (read_document shows list items and their list_id).",
      });
    }
    if (para.isListItem) para.detachFromList();
    // Without a style of its own it looks like the items it joins, not like its neighbor.
    if (!block.style && target) para.style = target.style;
    para.attachToList(targetList.id, block.level);
    // Join that list as it is formatted: redefining its levels would restyle its items.
    list.listId = targetList.id;
    list.kind = block.kind;
    list.levelsSet = new Set([0, 1, 2, 3, 4, 5, 6, 7, 8]);
    return;
  }

  await ctx.sync();
  const building = list.listId !== undefined ? list.kind : undefined;
  let inheritedKind: ListKind | undefined;
  if (para.isListItem && first && building === undefined) {
    const inherited = para.list;
    inherited.load("id,levelTypes");
    await ctx.sync();
    inheritedKind = inherited.levelTypes[block.level] === Word.ListLevelType.number ? "number" : "bullet";
    list.listId = inherited.id;
  }

  switch (listStep({ kind: block.kind, building, inheritsList: para.isListItem, first, inheritedKind })) {
    case "attach":
      // Inserted right after the previous item, so it already has that item's style.
      if (para.isListItem) para.detachFromList();
      para.attachToList(list.listId!, block.level);
      break;
    case "continue_anchor":
      // Continue the anchor's list as it is formatted: redefining its levels would restyle the
      // items already in it. The paragraph keeps the anchor item's style.
      list.kind = block.kind;
      list.levelsSet = new Set([0, 1, 2, 3, 4, 5, 6, 7, 8]);
      para.listItem.level = block.level;
      break;
    case "start_new": {
      if (para.isListItem) para.detachFromList();
      // Otherwise it keeps the style of the paragraph it was inserted next to, such as a heading.
      if (!block.style) para.styleBuiltIn = Word.BuiltInStyleName.listParagraph;
      const l = para.startNewList();
      l.load("id");
      await ctx.sync();
      list.listId = l.id;
      list.kind = block.kind;
      list.levelsSet.clear();
      para.listItem.level = block.level;
      break;
    }
  }
  if (!list.levelsSet.has(block.level)) {
    const l = para.list;
    if (block.kind === "bullet") l.setLevelBullet(block.level, Word.ListBullet.solid);
    else l.setLevelNumbering(block.level, Word.ListNumbering.arabic, [block.level, "."]);
    list.levelsSet.add(block.level);
  }
}

/** Inserts runs as plain text first, then formats each range, so no run inherits from the previous one. */
export function writeRuns(para: Word.Paragraph, runs: readonly Run[]): void {
  const ranges = runs.map((r) => para.insertText(r.text, "End"));
  ranges.forEach((range, i) => {
    const run = runs[i]!;
    if (run.math) range.insertOoxml(ooxmlPackage(`<w:p>${latexToOmml(run.text)}</w:p>`), "Replace");
    else formatRange(range, run);
  });
}

function formatRange(range: Word.Range, run: Run): void {
  const props = fontProps(run);
  if (Object.keys(props).length) range.font.set(props as Word.Interfaces.FontUpdateData);
  if (run.char_style) applyStyle(range, run.char_style);
  if (run.link) range.hyperlink = run.link;
}

function plainText(cell: Cell | undefined): string {
  if (!cell) return "";
  return contentToRuns(cell)
    .map((r) => (r.math ? "" : r.text))
    .join("");
}

function hasFormatting(cell: Cell): boolean {
  return contentToRuns(cell).some((r) => Object.keys(r).length > 1);
}
