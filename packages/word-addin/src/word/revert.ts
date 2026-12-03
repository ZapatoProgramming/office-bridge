import { BridgeError, type RevertResult } from "@office-bridge/core";
import { chooseAnchor, rebindPositions, type Placement } from "./anchor.js";
import { resolveContainer } from "./containers.js";
import { followMoves, watchIds } from "./id-moves.js";
import { tryResolve, wholeRange } from "./refs.js";
import type { WordState } from "./state.js";
import type { RestoreItem, UndoRecord } from "./undo-record.js";

/**
 * Undoes a batch: for each op, newest first, delete what it created and put back what it changed,
 * from the in-memory OOXML snapshots. Restored blocks get their old aliases back.
 */
export async function revertRecord(
  ctx: Word.RequestContext,
  state: WordState,
  record: UndoRecord,
  force: boolean,
): Promise<RevertResult> {
  if (!force) {
    const stale = record.touched.filter((alias) => {
      const guid = state.aliases.guidFor(alias);
      return guid !== undefined && state.tracker.editedSince(guid, record.appliedAt);
    });
    if (stale.length) {
      throw new BridgeError("STALE_BLOCK", `The user edited ${stale.join(", ")} after this batch.`, {
        details: { ids: stale },
        hint: "Tell the user which parts they changed; undo with force: true only if they agree to lose those edits.",
      });
    }
  }

  const removed: string[] = [];
  const restored: string[] = [];

  for (const op of [...record.ops].reverse()) {
    const removedParas: { para: Word.Paragraph; next: Word.Paragraph }[] = [];
    for (const alias of op.remove) {
      const ref = await tryResolve(ctx, state, alias);
      if (!ref) continue;
      if (ref.kind === "p") {
        const next = ref.para.getNextOrNullObject();
        next.load("uniqueLocalId");
        removedParas.push({ para: ref.para, next });
        ref.para.delete();
      } else ref.table.delete();
      removed.push(alias);
    }
    if (op.remove.length) await ctx.sync();
    for (const r of removedParas) if (r.next.isNullObject) await dropKeptLast(ctx, state, r.para);

    const missing = new Set(op.restore.filter((r) => !r.inPlace).flatMap((r) => r.snapshot.positions.map((p) => p.alias)));
    for (const item of op.restore) {
      const aliases = await restore(ctx, state, item, missing);
      aliases.forEach((a) => missing.delete(a));
      restored.push(...aliases);
    }
  }
  return { restored, removed };
}

/**
 * Word never deletes the last paragraph of a container, only empties it, so undoing blocks added at
 * the end leaves an empty paragraph behind. Move the previous paragraph into it instead: its OOXML
 * replaces the kept one, the original goes, and its alias follows. A container with nothing else,
 * or a table before it (which needs a paragraph after it), keeps the empty paragraph.
 */
async function dropKeptLast(ctx: Word.RequestContext, state: WordState, last: Word.Paragraph): Promise<void> {
  const prev = last.getPreviousOrNullObject();
  prev.load("uniqueLocalId,tableNestingLevel");
  last.load("text");
  await ctx.sync();
  if (last.text !== "" || prev.isNullObject || prev.tableNestingLevel > 0) return;
  const ooxml = prev.getOoxml();
  await ctx.sync();
  const inserted = last.insertOoxml(ooxml.value, "Replace");
  prev.delete();
  const paras = inserted.paragraphs;
  paras.load("items/uniqueLocalId,items/text,items/tableNestingLevel");
  await ctx.sync();
  // As in restore: inserting a whole paragraph's OOXML can leave an extra empty paragraph.
  for (const extra of paras.items.slice(1)) if (extra.text === "" && extra.tableNestingLevel === 0) extra.delete();
  const moved = paras.items[0];
  if (!moved) return;
  if (paras.items.length > 1) await ctx.sync();
  const alias = state.aliases.peek(prev.uniqueLocalId, "p");
  if (alias) followMoves(state.aliases, state.tracker, [{ alias, before: prev.uniqueLocalId, after: moved.uniqueLocalId }]);
  state.own.mark([moved.uniqueLocalId]);
}

async function restore(
  ctx: Word.RequestContext,
  state: WordState,
  item: RestoreItem,
  missing: Set<string>,
): Promise<string[]> {
  let inserted: Word.Range;
  if (item.sole) {
    const body = await resolveContainer(ctx, item.sole);
    const paras = body.paragraphs;
    paras.load("items/text");
    body.tables.load("items");
    await ctx.sync();
    const only = paras.items.length === 1 && body.tables.items.length === 0 ? paras.items[0] : undefined;
    // The user added content since: leave it rather than add an empty paragraph to it.
    if (!only || only.text !== "") return [];
    inserted = only.insertOoxml(item.snapshot.ooxml, "Replace");
  } else if (item.inPlace) {
    const ref = await tryResolve(ctx, state, item.inPlace);
    if (!ref || ref.kind !== "p") {
      throw new BridgeError("STALE_BLOCK", `${item.inPlace} was removed after this batch; it can't be restored in place.`, {
        details: { ids: [item.inPlace] },
      });
    }
    inserted = ref.para.insertOoxml(item.snapshot.ooxml, "Replace");
  } else {
    inserted = await insertAt(ctx, state, chooseAnchor(item.anchor, missing), item, missing);
  }

  const paras = inserted.paragraphs;
  paras.load("items/uniqueLocalId,items/text,items/tableNestingLevel");
  await ctx.sync();

  // Inserting a whole paragraph's OOXML can leave an extra empty paragraph behind; drop it.
  let items = paras.items;
  if (item.snapshot.kind === "p" && items.length > 1) {
    for (const extra of items.slice(1)) if (extra.text === "" && extra.tableNestingLevel === 0) extra.delete();
    items = items.slice(0, 1);
    await ctx.sync();
  }

  const guids = items.map((p) => p.uniqueLocalId);
  for (const { alias, guid } of rebindPositions(item.snapshot.positions, guids)) state.aliases.rebind(alias, guid);
  state.own.mark(guids);
  state.tracker.agentSaw(guids, Date.now());
  return item.snapshot.positions.map((p) => p.alias);
}

async function insertAt(
  ctx: Word.RequestContext,
  state: WordState,
  placement: Placement,
  item: RestoreItem,
  missing: Set<string>,
): Promise<Word.Range> {
  if ("alias" in placement) {
    const ref = await tryResolve(ctx, state, placement.alias);
    if (ref?.kind === "p" && placement.where === "After" && (await tableFollows(ctx, ref.para))) {
      return insertBetween(ctx, state, ref.para, item.snapshot.ooxml);
    }
    if (ref) {
      // After the last paragraph, Word gives the neighbor a new id: keep its alias on it, before
      // the restored blocks get theirs.
      const settle =
        ref.kind === "p" && placement.where === "After" ? await watchIds(ctx, state, [{ para: ref.para, guid: ref.guid }]) : undefined;
      const range = wholeRange(ref).insertOoxml(item.snapshot.ooxml, placement.where);
      await settle?.();
      return range;
    }
    // The user removed that neighbor too: try the other side, then the container start.
    missing.add(placement.alias);
    return insertAt(ctx, state, chooseAnchor(item.anchor, missing), item, missing);
  }
  const body = await resolveContainer(ctx, placement.container);
  return body.insertOoxml(item.snapshot.ooxml, "Start");
}

async function tableFollows(ctx: Word.RequestContext, para: Word.Paragraph): Promise<boolean> {
  const next = para.getNextOrNullObject();
  next.load("tableNestingLevel");
  await ctx.sync();
  return !next.isNullObject && next.tableNestingLevel > 0;
}

/**
 * Right after a paragraph that a table follows: inserting "after" it would land in the table's first
 * cell. The blocks go in before an empty holder paragraph placed there instead, and the holder goes
 * (unless what was restored ends with a table, which it then keeps apart from the next one). Word
 * for Mac points the holder's proxy at the first inserted paragraph, so it is reached by id.
 */
async function insertBetween(
  ctx: Word.RequestContext,
  state: WordState,
  para: Word.Paragraph,
  ooxml: string,
): Promise<Word.Range> {
  const settle = await watchIds(ctx, state, [{ para }]);
  const placed = para.insertParagraph("", "After");
  placed.load("uniqueLocalId");
  await ctx.sync();
  await settle();
  const holderId = placed.uniqueLocalId;
  const inserted = ctx.document.getParagraphByUniqueLocalId(holderId).getRange("Whole").insertOoxml(ooxml, "Before");
  const holder = ctx.document.getParagraphByUniqueLocalId(holderId);
  const prev = holder.getPreviousOrNullObject();
  prev.load("tableNestingLevel");
  await ctx.sync();
  if (prev.isNullObject || prev.tableNestingLevel === 0) holder.delete();
  else holder.styleBuiltIn = Word.BuiltInStyleName.normal;
  return inserted;
}
