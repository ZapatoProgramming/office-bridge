import { contentToRuns, type Cell, type Run, type WriteBlock } from "@office-bridge/core";
import { listStep, type ListKind } from "./list-step.js";
import { alignmentOf, applyStyle, fontProps, headingBuiltIn } from "./style-map.js";
import { isAddedTrailing } from "./trailing.js";

export type InsertPoint =
  | { kind: "para"; para: Word.Paragraph; where: "Before" | "After" }
  | { kind: "table"; table: Word.Table; where: "Before" | "After" }
  | { kind: "body"; body: Word.Body; where: "Start" | "End"; reuse?: Word.Paragraph }
  /** An empty paragraph Word added after a table or page break (see trailing.ts): the next block goes into it. */
  | { kind: "into"; para: Word.Paragraph; afterTable: boolean };

export type Created = { kind: "p"; para: Word.Paragraph } | { kind: "t"; table: Word.Table; first: Word.Paragraph };

/** Continue a list across consecutive list_item blocks (and from an anchor that is itself a list item). */
export interface ListContext {
  listId?: number;
  kind?: "bullet" | "number";
  levelsSet: Set<number>;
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
): Promise<Created[]> {
  const created: Created[] = [];
  const plainParas: Word.Paragraph[] = [];
  let at: InsertPoint = point;

  for (const [index, block] of blocks.entries()) {
    if (block.type === "table") {
      const nextBefore = await nextIdBefore(ctx, at);
      const { table, first, spacer } = insertTable(at, block);
      if (spacer) created.push({ kind: "p", para: spacer });
      created.push({ kind: "t", table, first });
      at = await pointAfterTable(ctx, table, nextBefore);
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
        writeRuns(para, contentToRuns(block));
        plainParas.push(para);
        list.listId = undefined;
        break;
      case "paragraph":
        if (block.style) applyStyle(para, block.style);
        else para.styleBuiltIn = Word.BuiltInStyleName.normal;
        if (block.align) para.alignment = alignmentOf(block.align);
        writeRuns(para, contentToRuns(block));
        plainParas.push(para);
        list.listId = undefined;
        break;
      case "image": {
        para.styleBuiltIn = Word.BuiltInStyleName.normal;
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
      case "page_break": {
        para.styleBuiltIn = Word.BuiltInStyleName.normal;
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
        await makeListItem(ctx, para, block, list, index === 0);
        writeRuns(para, contentToRuns(block));
        break;
    }
  }

  if (at.kind === "into") {
    // Nothing went into the paragraph Word added. At the end it has to stay: make it a plain
    // paragraph rather than a copy of the anchor (an empty heading). Elsewhere, remove it.
    const next = at.para.getNextOrNullObject();
    next.load("uniqueLocalId");
    await ctx.sync();
    if (next.isNullObject) {
      // Reported as created, so undo removes it along with the table or break before it.
      at.para.styleBuiltIn = Word.BuiltInStyleName.normal;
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
 * Id of the paragraph that follows the insertion point now: null at the end of the container,
 * undefined where a table can't leave a paragraph behind (inserting before a block).
 */
async function nextIdBefore(ctx: Word.RequestContext, at: InsertPoint): Promise<string | null | undefined> {
  if (at.kind === "into") return null;
  if (at.kind === "body") return at.where === "End" ? null : undefined;
  if (at.kind !== "para" || at.where !== "After") return undefined;
  const next = at.para.getNextOrNullObject();
  next.load("uniqueLocalId");
  await ctx.sync();
  return next.isNullObject ? null : next.uniqueLocalId;
}

async function pointAfterTable(ctx: Word.RequestContext, table: Word.Table, nextBefore: string | null | undefined): Promise<InsertPoint> {
  if (nextBefore !== undefined) {
    const after = table.getParagraphAfterOrNullObject();
    after.load("uniqueLocalId,text");
    await ctx.sync();
    if (!after.isNullObject && isAddedTrailing({ nextBefore, after: { id: after.uniqueLocalId, text: after.text } })) {
      return { kind: "into", para: after, afterTable: true };
    }
  }
  return { kind: "table", table, where: "After" };
}

function insertTable(
  at: InsertPoint,
  block: Extract<WriteBlock, { type: "table" }>,
): { table: Word.Table; first: Word.Paragraph; spacer?: Word.Paragraph } {
  const rows = block.rows.length;
  const cols = Math.max(...block.rows.map((r) => r.length));
  const values = block.rows.map((r) => Array.from({ length: cols }, (_, c) => plainText(r[c])));

  let table: Word.Table;
  let spacer: Word.Paragraph | undefined;
  if (at.kind === "para") table = at.para.insertTable(rows, cols, at.where, values);
  else if (at.kind === "into") {
    if (at.afterTable) {
      // Adjacent tables merge in Word: the paragraph after the previous table stays between them.
      spacer = at.para;
      spacer.styleBuiltIn = Word.BuiltInStyleName.normal;
      table = at.para.insertTable(rows, cols, "After", values);
    } else table = at.para.insertTable(rows, cols, "Before", values);
  } else if (at.kind === "table") {
    // Adjacent tables merge in Word; keep a paragraph between them.
    spacer = at.table.insertParagraph("", at.where);
    spacer.styleBuiltIn = Word.BuiltInStyleName.normal;
    table = spacer.insertTable(rows, cols, at.where, values);
  } else if (at.reuse) {
    table = at.reuse.insertTable(rows, cols, "Before", values);
  } else table = at.body.insertTable(rows, cols, at.where, values);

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
  return spacer ? { table, first, spacer } : { table, first };
}

async function makeListItem(
  ctx: Word.RequestContext,
  para: Word.Paragraph,
  block: Extract<WriteBlock, { type: "list_item" }>,
  list: ListContext,
  first: boolean,
): Promise<void> {
  if (block.style) {
    applyStyle(para, block.style);
    list.listId = undefined;
    return;
  }
  para.load("isListItem");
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
      para.styleBuiltIn = Word.BuiltInStyleName.listParagraph;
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
  ranges.forEach((range, i) => formatRange(range, runs[i]!));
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
    .map((r) => r.text)
    .join("");
}

function hasFormatting(cell: Cell): boolean {
  return contentToRuns(cell).some((r) => Object.keys(r).length > 1);
}
