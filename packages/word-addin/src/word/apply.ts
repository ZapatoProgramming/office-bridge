import {
  BridgeError,
  contentToRuns,
  toErrorPayload,
  type ApplyRequest,
  type ApplyResult,
  type Op,
  type OpResult,
  type WriteBlock,
} from "@office-bridge/core";
import type { Anchor, Position } from "./anchor.js";
import { resolveContainer } from "./containers.js";
import { neighborsOf, resolveRefs, tryResolve, wholeRange, type Ref } from "./refs.js";
import { revertRecord } from "./revert.js";
import type { WordState } from "./state.js";
import { alignmentOf, applyStyle } from "./style-map.js";
import type { OpUndo, RestoreItem, Snapshot, UndoRecord } from "./undo-record.js";
import { insertBlocks, writeRuns, type Created, type InsertPoint, type ListContext, type WriteEnv } from "./write.js";
import { keepBetweenTables } from "./separators.js";
import { followMoves, watchIds } from "./id-moves.js";
import { planTableUpdate } from "./table-plan.js";

const FOLLOW_QUIET_MS = 3000;

interface OpOutcome {
  undo: OpUndo;
  created: string[];
  touched: string[];
  count?: number;
  /** Paragraphs emptied instead of deleted, so two tables don't merge. */
  kept?: string[];
  /** The block to scroll to if this is the last op. */
  focus?: Word.Paragraph;
}

export async function applyBatch(state: WordState, req: ApplyRequest): Promise<ApplyResult> {
  return Word.run(async (ctx) => {
    state.own.begin();
    try {
      // Phase 1: resolve every referenced block and refuse stale ones before changing anything.
      const refs = await resolveRefs(ctx, state, referencedAliases(req.ops));
      const stale = [...new Set([...staleTargets(state, req.ops, refs), ...(await staleTables(ctx, state, req.ops, refs))])];
      if (stale.length) {
        throw new BridgeError("STALE_BLOCK", `The user edited ${stale.join(", ")} since you last read them.`, {
          details: { ids: stale },
        });
      }

      // Phase 2: one op at a time, synced, so failures point at an op and undo stays exact.
      const record: UndoRecord = { appliedAt: Date.now(), ops: [], touched: [] };
      const results: ApplyResult["results"] = [];
      let focus: Word.Paragraph | undefined;

      const env: WriteEnv = { fontReset: !!state.caps.fontReset, paragraphOf: (alias) => refs.get(alias)?.para };
      for (let i = 0; i < req.ops.length; i++) {
        try {
          const out = await execOp(ctx, state, req.ops[i]!, refs, env);
          record.ops.push(out.undo);
          record.touched.push(...out.touched);
          const result: OpResult = { created: out.created };
          if (out.count !== undefined) result.count = out.count;
          if (out.kept?.length) {
            result.kept_empty = out.kept;
            result.note = `${out.kept.join(", ")} kept as an empty paragraph so two tables don't merge.`;
          }
          results.push(result);
          focus = out.focus ?? focus;
        } catch (e) {
          return await failed(ctx, state, req, record, results, i, e);
        }
      }

      const res: ApplyResult = { applied: req.ops.length, results, record };
      if (req.follow && focus) {
        if (Date.now() - state.tracker.lastUserActivity() < FOLLOW_QUIET_MS) res.follow_skipped = true;
        else {
          state.own.selecting();
          focus.select("Start");
          await ctx.sync();
        }
      }
      return res;
    } finally {
      state.own.end();
    }
  });
}

async function failed(
  ctx: Word.RequestContext,
  state: WordState,
  req: ApplyRequest,
  record: UndoRecord,
  results: ApplyResult["results"],
  index: number,
  e: unknown,
): Promise<ApplyResult> {
  const error = toErrorPayload(e);
  if (req.on_error === "stop" || record.ops.length === 0) {
    return { applied: index, results, record, failed_op: index, error, rolled_back: record.ops.length === 0 && req.on_error === "rollback" };
  }
  try {
    await revertRecord(ctx, state, record, true);
    return { applied: 0, results: [], record, failed_op: index, error, rolled_back: true };
  } catch (re) {
    const why = toErrorPayload(re).message;
    return {
      applied: index,
      results,
      record,
      failed_op: index,
      error: { ...error, message: `${error.message} (rollback also failed: ${why})` },
      rolled_back: false,
    };
  }
}

function referencedAliases(ops: readonly Op[]): string[] {
  const listTargets = (blocks: readonly WriteBlock[]) =>
    blocks.flatMap((b) => (b.type === "list_item" && b.continue_list !== undefined ? [b.continue_list] : []));
  return ops.flatMap((o) => {
    switch (o.op) {
      case "insert":
        return [...(o.anchor ? [o.anchor] : []), ...listTargets(o.blocks)];
      case "update":
      case "update_table":
        return [o.id];
      case "replace":
        return [o.id, ...listTargets(o.blocks)];
      case "delete":
        return o.ids ?? [o.from!, o.to!];
      case "find_replace":
        return o.scope ? [o.scope.from, o.scope.to] : [];
      case "copy":
      case "move":
        return [...(o.ids ?? [o.from!, o.to!]), ...(o.anchor ? [o.anchor] : [])];
    }
  });
}

function staleTargets(state: WordState, ops: readonly Op[], refs: Map<string, Ref>): string[] {
  const stale = new Set<string>();
  const check = (alias: string, force?: boolean) => {
    const ref = refs.get(alias);
    if (!force && ref && state.tracker.isStale(ref.guid)) stale.add(alias);
  };
  for (const o of ops) {
    if (o.op === "update" || o.op === "update_table" || o.op === "replace") check(o.id, o.force);
    if (o.op === "delete" || o.op === "move") (o.ids ?? [o.from!, o.to!]).forEach((a) => check(a, o.force));
  }
  return [...stale];
}

/**
 * A table is known by its first cell, but the user may be typing in any cell: a table is stale
 * when any of its paragraphs changed after the agent last saw the table.
 */
async function staleTables(ctx: Word.RequestContext, state: WordState, ops: readonly Op[], refs: Map<string, Ref>): Promise<string[]> {
  const targets = new Set<string>();
  for (const o of ops) {
    if ((o.op === "update_table" || o.op === "replace") && !o.force) targets.add(o.id);
    if ((o.op === "delete" || o.op === "move") && !o.force) (o.ids ?? [o.from!, o.to!]).forEach((a) => targets.add(a));
  }
  const tables = [...targets].flatMap((alias) => {
    const ref = refs.get(alias);
    if (ref?.kind !== "t") return [];
    const paras = ref.table.getRange("Whole").paragraphs;
    paras.load("items/uniqueLocalId");
    return [{ alias, ref, paras }];
  });
  if (!tables.length) return [];
  await ctx.sync();
  return tables
    .filter(({ ref, paras }) => {
      const seen = state.tracker.lastSeen(ref.guid) ?? 0;
      return paras.items.some((p) => state.tracker.editedSince(p.uniqueLocalId, seen));
    })
    .map((t) => t.alias);
}

async function execOp(
  ctx: Word.RequestContext,
  state: WordState,
  op: Op,
  refs: Map<string, Ref>,
  env: WriteEnv,
): Promise<OpOutcome> {
  switch (op.op) {
    case "insert":
      return execInsert(ctx, state, op, refs, env);
    case "update":
      return execUpdate(ctx, state, op, refs.get(op.id)!);
    case "update_table":
      return execUpdateTable(ctx, state, op, refs.get(op.id)!);
    case "replace":
      return execReplace(ctx, state, op, refs.get(op.id)!, env);
    case "delete":
      return op.ids
        ? execDeleteIds(ctx, state, [...new Set(op.ids)].map((a) => refs.get(a)!))
        : execDeleteRange(ctx, state, op, refs);
    case "find_replace":
      return execFindReplace(ctx, state, op, refs);
    case "copy":
    case "move":
      return execCopyMove(ctx, state, op, refs);
  }
}

/* ───────── insert ───────── */

async function execInsert(
  ctx: Word.RequestContext,
  state: WordState,
  op: Extract<Op, { op: "insert" }>,
  refs: Map<string, Ref>,
  env: WriteEnv,
): Promise<OpOutcome> {
  const restore: RestoreItem[] = [];
  let point: InsertPoint;
  // Paragraphs whose id Word may move onto a new block: see id-moves.ts.
  const atRisk: { para: Word.Paragraph; guid?: string }[] = [];

  if (op.anchor) {
    const ref = refs.get(op.anchor)!;
    const where = op.position === "before" ? "Before" : "After";
    point = ref.kind === "p" ? { kind: "para", para: ref.para, where } : { kind: "table", table: ref.table, where };
    if (ref.kind === "p" && where === "After") atRisk.push({ para: ref.para, guid: ref.guid });
  } else {
    const container = op.container ?? "body";
    const body = await resolveContainer(ctx, container);
    point = { kind: "body", body, where: op.position === "start" ? "Start" : "End" };
    const paras = body.paragraphs;
    paras.load("items/uniqueLocalId,items/text,items/isListItem");
    body.tables.load("items");
    await ctx.sync();
    const only = paras.items.length === 1 ? paras.items[0] : undefined;
    const firstIsText = op.blocks[0]?.type !== "table";
    if (only && only.text === "" && !only.isListItem && body.tables.items.length === 0 && firstIsText) {
      // A new document has one empty paragraph: write into it instead of leaving it above the
      // content. Undo removes everything and restores it into the paragraph Word always keeps.
      const alias = state.aliases.aliasFor(only.uniqueLocalId, "p");
      restore.push({
        snapshot: await snapshot(ctx, { kind: "p", alias, guid: only.uniqueLocalId, para: only }),
        anchor: { container },
        sole: container,
      });
      point.reuse = only;
      atRisk.push({ para: only, guid: only.uniqueLocalId });
    } else if (point.where === "End") {
      // A proxy of its own, loaded before the insert, stays on this paragraph's text.
      atRisk.push({ para: body.paragraphs.getLast() });
    }
  }

  const settle = await watchIds(ctx, state, atRisk);
  const list: ListContext = { levelsSet: new Set() };
  const created = await insertBlocks(ctx, point, op.blocks, list, env);
  await settle();
  const aliases = createdAliases(state, created);
  const last = created[created.length - 1];
  const out: OpOutcome = { undo: { remove: aliases, restore }, created: aliases, touched: aliases };
  if (last) out.focus = last.kind === "p" ? last.para : last.first;
  return out;
}

/* ───────── update ───────── */

async function execUpdate(
  ctx: Word.RequestContext,
  state: WordState,
  op: Extract<Op, { op: "update" }>,
  ref: Ref,
): Promise<OpOutcome> {
  if (ref.kind !== "p") {
    throw new BridgeError("INVALID_OP", `${ref.alias} is a table; use replace to change a table.`);
  }
  const snap = await snapshot(ctx, ref);
  if (op.style) applyStyle(ref.para, op.style);
  if (op.align) ref.para.alignment = alignmentOf(op.align);
  if (op.text !== undefined || op.runs !== undefined || op.md !== undefined) {
    // Clear, then append: replacing in place would carry the old first character's formatting over.
    ref.para.getRange("Content").delete();
    writeRuns(ref.para, contentToRuns(op));
  }
  await ctx.sync();
  mark(state, [ref.guid]);
  return {
    undo: { remove: [], restore: [{ snapshot: snap, anchor: { container: "body" }, inPlace: ref.alias }] },
    created: [],
    touched: [ref.alias],
    focus: ref.para,
  };
}

/* ───────── update_table ───────── */

async function execUpdateTable(
  ctx: Word.RequestContext,
  state: WordState,
  op: Extract<Op, { op: "update_table" }>,
  ref: Ref,
): Promise<OpOutcome> {
  if (ref.kind !== "t") throw new BridgeError("INVALID_OP", `${ref.alias} is not a table; use update for paragraphs.`);
  const table = ref.table;
  table.load("values");
  await ctx.sync();
  const plan = planTableUpdate(table.values, op.rows ? { rows: op.rows } : { cells: op.cells ?? [] });
  const anchor = await anchorOf(ctx, state, ref);
  const snap = await snapshot(ctx, ref);

  // Rows and columns change at the end; Word formats new ones like their neighbors.
  if (plan.deleteRows) table.deleteRows(plan.rows, plan.deleteRows);
  if (plan.addRows) table.addRows("End", plan.addRows);
  if (plan.deleteCols) table.deleteColumns(plan.cols, plan.deleteCols);
  if (plan.addCols) table.addColumns("End", plan.addCols);
  if (op.header_rows !== undefined) table.headerRowCount = op.header_rows;
  for (const { row, col, cell } of plan.writes) {
    const tc = table.getCell(row, col);
    if (cell.text !== undefined || cell.runs !== undefined || cell.md !== undefined) {
      // Clear, then append: the text takes the cell's paragraph formatting, as update does.
      tc.body.getRange("Content").delete();
      writeRuns(tc.body.paragraphs.getFirst(), contentToRuns(cell));
    }
    if (cell.fill) tc.shadingColor = cell.fill.startsWith("#") ? cell.fill : `#${cell.fill}`;
    if (cell.align) tc.horizontalAlignment = alignmentOf(cell.align);
  }
  await ctx.sync();

  // The table is known by its first cell's paragraph; rewriting that cell can give it a new id.
  const first = table.getCell(0, 0).body.paragraphs.getFirst();
  first.load("uniqueLocalId");
  await ctx.sync();
  followMoves(state.aliases, state.tracker, [{ alias: ref.alias, before: ref.guid, after: first.uniqueLocalId }]);
  mark(state, [first.uniqueLocalId]);
  return {
    undo: { remove: [ref.alias], restore: [{ snapshot: snap, anchor }] },
    created: [],
    touched: [ref.alias],
    focus: first,
  };
}

/* ───────── replace ───────── */

async function execReplace(
  ctx: Word.RequestContext,
  state: WordState,
  op: Extract<Op, { op: "replace" }>,
  ref: Ref,
  env: WriteEnv,
): Promise<OpOutcome> {
  const anchor = await anchorOf(ctx, state, ref);
  const snap = await snapshot(ctx, ref);
  const list: ListContext = { levelsSet: new Set() };
  let created: Created[];
  let kept: string[] = [];
  if (ref.kind === "t") {
    // Remove the table first and write in its place, before the paragraph that always follows a
    // table: writing next to the table would leave an empty paragraph where it was.
    const after = ref.table.getParagraphAfterOrNullObject();
    const before = ref.table.getParagraphBeforeOrNullObject();
    after.load("uniqueLocalId");
    before.load("uniqueLocalId");
    await ctx.sync();
    ref.table.delete();
    await ctx.sync();
    if (!after.isNullObject) created = await insertBlocks(ctx, { kind: "para", para: after, where: "Before" }, op.blocks, list, env);
    else {
      const settle = before.isNullObject ? async () => {} : await watchIds(ctx, state, [{ para: before }]);
      const point: InsertPoint = before.isNullObject
        ? { kind: "body", body: await resolveContainer(ctx, anchor.container), where: "Start" }
        : { kind: "para", para: before, where: "After" };
      created = await insertBlocks(ctx, point, op.blocks, list, env);
      await settle();
    }
  } else {
    created = await insertBlocks(ctx, { kind: "para", para: ref.para, where: "Before" }, op.blocks, list, env);
    // The new blocks now precede the paragraph: if it sits between two tables, it stays, emptied.
    const n = await neighborsOf(ctx, state, ref);
    if (n.prev?.startsWith("t") && n.next?.startsWith("t")) {
      await emptyParagraph(ctx, ref.para);
      mark(state, [ref.guid]);
      kept = [ref.alias];
    } else ref.para.delete();
    await ctx.sync();
  }
  const aliases = createdAliases(state, created);
  const last = created[created.length - 1];
  const restore: RestoreItem = kept.length ? { snapshot: snap, anchor, inPlace: ref.alias } : { snapshot: snap, anchor };
  const out: OpOutcome = {
    undo: { remove: aliases, restore: [restore] },
    created: aliases,
    touched: [...aliases, ...kept],
    kept,
  };
  if (last) out.focus = last.kind === "p" ? last.para : last.first;
  return out;
}

/* ───────── delete ───────── */

async function execDeleteIds(ctx: Word.RequestContext, state: WordState, targets: Ref[]): Promise<OpOutcome> {
  const anchors: Anchor[] = [];
  for (const ref of targets) anchors.push(await anchorOf(ctx, state, ref));
  const keep = new Set(
    keepBetweenTables(targets.map((ref, i) => ({ alias: ref.alias, kind: ref.kind, ...anchors[i]! }))),
  );
  const restore: RestoreItem[] = [];
  for (const [i, ref] of targets.entries()) {
    const item: RestoreItem = { snapshot: await snapshot(ctx, ref), anchor: anchors[i]! };
    if (keep.has(ref.alias)) item.inPlace = ref.alias;
    restore.push(item);
  }
  for (const ref of targets) {
    if (keep.has(ref.alias)) continue;
    if (ref.kind === "p") ref.para.delete();
    else ref.table.delete();
  }
  for (const ref of targets) if (keep.has(ref.alias) && ref.kind === "p") await emptyParagraph(ctx, ref.para);
  await ctx.sync();
  mark(state, targets.map((r) => r.guid));
  return { undo: { remove: [], restore }, created: [], touched: [...keep], kept: [...keep] };
}

/** A paragraph kept to separate two tables: no text, Normal style, not in a list, no direct formatting. */
async function emptyParagraph(ctx: Word.RequestContext, para: Word.Paragraph): Promise<void> {
  para.load("isListItem");
  await ctx.sync();
  if (para.isListItem) para.detachFromList();
  para.getRange("Content").delete();
  normalizeEmpty(para);
}

async function execDeleteRange(
  ctx: Word.RequestContext,
  state: WordState,
  op: { from?: string | undefined; to?: string | undefined; force?: boolean | undefined },
  refs: Map<string, Ref>,
): Promise<OpOutcome> {
  const from = refs.get(op.from!)!;
  let to = refs.get(op.to!)!;
  const prev = (await neighborsOf(ctx, state, from)).prev;
  let next = (await neighborsOf(ctx, state, to)).next;

  // Between two tables the range's last block (always a paragraph there) stays, emptied.
  let kept: Ref | undefined;
  if (prev?.startsWith("t") && next?.startsWith("t") && to.kind === "p") {
    kept = to;
    if (from.alias === to.alias) {
      if (!op.force && state.tracker.isStale(to.guid)) throw staleRange(op);
      const snap = await snapshot(ctx, to);
      const anchor = await anchorOf(ctx, state, to);
      await emptyParagraph(ctx, to.para);
      await ctx.sync();
      mark(state, [to.guid]);
      return {
        undo: { remove: [], restore: [{ snapshot: snap, anchor, inPlace: to.alias }] },
        created: [],
        touched: [to.alias],
        kept: [to.alias],
      };
    }
    const before = (await neighborsOf(ctx, state, to)).prev;
    const shorter = before ? await tryResolve(ctx, state, before) : undefined;
    if (!shorter) throw new BridgeError("HOST_ERROR", "Couldn't find the block before the end of the range.");
    next = to.alias;
    to = shorter;
  }

  const range = wholeRange(from).expandTo(wholeRange(to));
  const paras = range.paragraphs;
  paras.load("items/uniqueLocalId");
  const ooxml = range.getOoxml();
  await ctx.sync();

  const guids = paras.items.map((p) => p.uniqueLocalId);
  if (!op.force) {
    const stale = [...guids, ...(kept ? [kept.guid] : [])].filter((g) => state.tracker.isStale(g));
    if (stale.length) throw staleRange(op);
  }
  const positions = rangePositions(state, guids);
  const anchor: Anchor = { container: "body" };
  if (prev) anchor.prev = prev;
  if (next) anchor.next = next;

  const restore: RestoreItem[] = [{ snapshot: { ooxml: ooxml.value, positions, kind: "range" }, anchor }];
  if (kept) restore.push({ snapshot: await snapshot(ctx, kept), anchor: await anchorOf(ctx, state, kept), inPlace: kept.alias });
  range.delete();
  if (kept) await emptyParagraph(ctx, kept.para);
  await ctx.sync();
  mark(state, kept ? [...guids, kept.guid] : guids);
  const out: OpOutcome = { undo: { remove: [], restore }, created: [], touched: kept ? [kept.alias] : [] };
  if (kept) out.kept = [kept.alias];
  return out;
}

function staleRange(op: { from?: string | undefined; to?: string | undefined }): BridgeError {
  return new BridgeError("STALE_BLOCK", "The user edited text inside that range since you last read it.", {
    details: { ids: [op.from, op.to] },
  });
}

/** Which paragraph of a deleted range carries which alias the agent already knows (tables: their first cell). */
function rangePositions(state: WordState, guids: string[]): Position[] {
  return guids.flatMap((g, index) =>
    (["p", "t"] as const).flatMap((kind) => {
      const alias = state.aliases.peek(g, kind);
      return alias ? [{ alias, index }] : [];
    }),
  );
}

/* ───────── find_replace ───────── */

async function execFindReplace(
  ctx: Word.RequestContext,
  state: WordState,
  op: Extract<Op, { op: "find_replace" }>,
  refs: Map<string, Ref>,
): Promise<OpOutcome> {
  const scope = op.scope
    ? wholeRange(refs.get(op.scope.from)!).expandTo(wholeRange(refs.get(op.scope.to)!))
    : (await resolveContainer(ctx, op.container ?? "body")).getRange("Whole");
  const matches = scope.search(op.find, { matchCase: op.match_case ?? false, matchWholeWord: op.whole_word ?? false });
  matches.load("items");
  await ctx.sync();
  if (matches.items.length === 0) return { undo: { remove: [], restore: [] }, created: [], touched: [], count: 0 };

  const owners = matches.items.map((m) => {
    const p = m.paragraphs.getFirst();
    p.load("uniqueLocalId");
    return p;
  });
  await ctx.sync();

  const byGuid = new Map<string, Word.Paragraph>();
  owners.forEach((p) => byGuid.set(p.uniqueLocalId, p));
  const stale = [...byGuid.keys()].filter((g) => state.tracker.isStale(g));
  if (stale.length && !op.force) {
    throw new BridgeError("STALE_BLOCK", "The user edited paragraphs with matches since you last read them.", {
      details: { ids: stale.map((g) => state.aliases.aliasFor(g, "p")) },
    });
  }

  const restore: RestoreItem[] = [];
  const touched: string[] = [];
  for (const [guid, para] of byGuid) {
    const alias = state.aliases.aliasFor(guid, "p");
    restore.push({ snapshot: await snapshot(ctx, { kind: "p", alias, guid, para }), anchor: { container: "body" }, inPlace: alias });
    touched.push(alias);
  }
  for (const m of matches.items) m.insertText(op.replace, "Replace");
  await ctx.sync();
  mark(state, [...byGuid.keys()]);
  return { undo: { remove: [], restore }, created: [], touched, count: matches.items.length };
}

/* ───────── copy / move ───────── */

interface TopBlock {
  guid: string;
  kind: "p" | "t";
  para: Word.Paragraph;
  /** An empty paragraph added between two tables, not a copy of anything. */
  isSpacer?: boolean;
}

/**
 * Copies blocks as OOXML, so tables keep borders, shading and widths, lists their numbering and
 * images their pictures. They go in, in order, before an empty holder paragraph placed at the
 * destination; the holder then goes unless it must separate two tables. A move copies, then deletes
 * the originals as delete does (keeping an emptied paragraph between tables), and the moved blocks
 * keep their ids.
 */
async function execCopyMove(
  ctx: Word.RequestContext,
  state: WordState,
  op: Extract<Op, { op: "copy" | "move" }>,
  refs: Map<string, Ref>,
): Promise<OpOutcome> {
  const sources: Ref[] = op.ids ? [...new Set(op.ids)].map((a) => refs.get(a)!) : [];
  const pieces: Array<{ range: Word.Range; startsWithTable: boolean }> = op.ids
    ? sources.map((ref) => ({ range: wholeRange(ref), startsWithTable: ref.kind === "t" }))
    : [
        {
          range: wholeRange(refs.get(op.from!)!).expandTo(wholeRange(refs.get(op.to!)!)),
          startsWithTable: refs.get(op.from!)!.kind === "t",
        },
      ];

  const xml = pieces.map((p) => p.range.getOoxml());
  const counts = pieces.map((p) => {
    const ps = p.range.paragraphs;
    ps.load("items/uniqueLocalId");
    return ps;
  });
  await ctx.sync();
  const originals = await Promise.all(pieces.map((p) => topBlocks(ctx, p.range)));

  // A moved range is deleted afterwards: refuse it now, before copying, if the user edited inside it.
  if (op.op === "move" && !op.ids && !op.force && counts[0]!.items.some((p) => state.tracker.isStale(p.uniqueLocalId))) {
    throw staleRange(op);
  }
  if (op.op === "move" && op.anchor) {
    const anchorGuid = refs.get(op.anchor)!.guid;
    if (counts.some((c) => c.items.some((p) => p.uniqueLocalId === anchorGuid))) {
      throw new BridgeError("INVALID_OP", `${op.anchor} is inside the blocks being moved.`);
    }
  }

  // The holder: an empty paragraph at the destination; everything is inserted right before it.
  // After an insert, Word for Mac points the holder's proxy at the first inserted paragraph, but
  // its id stays on the holder: always reach it by id.
  const { holder: placed, settle } = await placeHolder(ctx, state, op, refs);
  await settle();
  placed.load("uniqueLocalId");
  await ctx.sync();
  const holderId = placed.uniqueLocalId;
  const holder = () => ctx.document.getParagraphByUniqueLocalId(holderId);
  const created: TopBlock[] = [];
  for (const [i, piece] of pieces.entries()) {
    if (piece.startsWithTable) {
      const prev = holder().getPreviousOrNullObject();
      prev.load("tableNestingLevel");
      await ctx.sync();
      if (!prev.isNullObject && prev.tableNestingLevel > 0) {
        const spacer = holder().insertParagraph("", "Before");
        normalizeEmpty(spacer);
        spacer.load("uniqueLocalId");
        await ctx.sync();
        created.push({ guid: spacer.uniqueLocalId, kind: "p", para: spacer, isSpacer: true });
      }
    }
    const inserted = holder().getRange("Whole").insertOoxml(xml[i]!.value, "Before");
    await dropExtraEmpty(ctx, inserted, counts[i]!.items.length);
    created.push(...(await topBlocks(ctx, inserted)));
  }
  await settleHolder(ctx, holder(), created);

  const createdGuids = created.map((c) => c.guid);
  state.own.mark(createdGuids);
  state.tracker.agentSaw(createdGuids, Date.now());

  let restore: RestoreItem[] = [];
  let kept: string[] = [];
  if (op.op === "move") {
    const del = op.ids
      ? await execDeleteIds(ctx, state, sources)
      : await execDeleteRange(ctx, state, { from: op.from, to: op.to, force: op.force }, refs);
    restore = del.undo.restore;
    kept = del.kept ?? [];
    // The copies take over the ids of the blocks they replace (not of a paragraph kept emptied).
    const from = originals.flat();
    const to = created.filter((c) => !c.isSpacer);
    from.forEach((src, i) => {
      const alias = state.aliases.peek(src.guid, src.kind);
      const copy = to[i];
      if (!alias || !copy || copy.kind !== src.kind || kept.includes(alias)) return;
      state.aliases.rebind(alias, copy.guid);
      state.tracker.moved(src.guid, copy.guid);
    });
  }
  const aliases = created.map((c) => state.aliases.aliasFor(c.guid, c.kind));
  const out: OpOutcome = {
    undo: { remove: aliases, restore },
    created: aliases,
    touched: [...aliases, ...kept],
    kept,
  };
  const last = created[created.length - 1];
  if (last) out.focus = last.para;
  return out;
}

async function placeHolder(
  ctx: Word.RequestContext,
  state: WordState,
  op: Extract<Op, { op: "copy" | "move" }>,
  refs: Map<string, Ref>,
): Promise<{ holder: Word.Paragraph; settle: () => Promise<void> }> {
  if (op.anchor) {
    const ref = refs.get(op.anchor)!;
    const where = op.position === "before" ? "Before" : "After";
    const settle = await watchIds(ctx, state, ref.kind === "p" && where === "After" ? [{ para: ref.para, guid: ref.guid }] : []);
    const holder = ref.kind === "p" ? ref.para.insertParagraph("", where) : ref.table.insertParagraph("", where);
    return { holder, settle };
  }
  const body = await resolveContainer(ctx, op.container ?? "body");
  const settle = await watchIds(ctx, state, op.position === "end" ? [{ para: body.paragraphs.getLast() }] : []);
  return { holder: body.insertParagraph("", op.position === "start" ? "Start" : "End"), settle };
}

/** Top-level blocks of a range, in order: paragraphs outside tables, and tables by their first cell. */
async function topBlocks(ctx: Word.RequestContext, range: Word.Range): Promise<TopBlock[]> {
  const paras = range.paragraphs;
  paras.load("items/uniqueLocalId,items/tableNestingLevel");
  const tables = range.tables;
  tables.load("items/nestingLevel");
  await ctx.sync();
  const firsts = tables.items
    .filter((t) => t.nestingLevel === 1)
    .map((t) => {
      const p = t.getCell(0, 0).body.paragraphs.getFirst();
      p.load("uniqueLocalId");
      return p;
    });
  if (firsts.length) await ctx.sync();
  const tableFirst = new Set(firsts.map((p) => p.uniqueLocalId));
  return paras.items.flatMap((p): TopBlock[] => {
    if (p.tableNestingLevel === 0) return [{ guid: p.uniqueLocalId, kind: "p", para: p }];
    return tableFirst.has(p.uniqueLocalId) ? [{ guid: p.uniqueLocalId, kind: "t", para: p }] : [];
  });
}

/** Inserting whole paragraphs as OOXML can add an empty paragraph after them: drop what wasn't copied. */
async function dropExtraEmpty(ctx: Word.RequestContext, inserted: Word.Range, expected: number): Promise<void> {
  const paras = inserted.paragraphs;
  paras.load("items/text,items/tableNestingLevel");
  await ctx.sync();
  const extras = paras.items.slice(expected).filter((p) => p.text === "" && p.tableNestingLevel === 0);
  if (!extras.length) return;
  for (const p of extras) p.delete();
  await ctx.sync();
}

/**
 * The holder goes, unless it separates a copied table from a table after it. At the end of a
 * container Word won't delete it: the last copied paragraph moves into it instead.
 */
async function settleHolder(ctx: Word.RequestContext, holder: Word.Paragraph, created: TopBlock[]): Promise<void> {
  const prev = holder.getPreviousOrNullObject();
  const next = holder.getNextOrNullObject();
  prev.load("tableNestingLevel");
  next.load("tableNestingLevel");
  await ctx.sync();
  const afterTable = !prev.isNullObject && prev.tableNestingLevel > 0;
  const beforeTable = !next.isNullObject && next.tableNestingLevel > 0;
  if (afterTable && (beforeTable || next.isNullObject)) {
    normalizeEmpty(holder);
    holder.load("uniqueLocalId");
    await ctx.sync();
    created.push({ guid: holder.uniqueLocalId, kind: "p", para: holder, isSpacer: true });
    return;
  }
  const last = created[created.length - 1];
  if (next.isNullObject && last?.kind === "p") {
    const ox = last.para.getOoxml();
    await ctx.sync();
    const moved = holder.insertOoxml(ox.value, "Replace");
    last.para.delete();
    const paras = moved.paragraphs;
    paras.load("items/uniqueLocalId,items/text,items/tableNestingLevel");
    await ctx.sync();
    for (const extra of paras.items.slice(1)) if (extra.text === "" && extra.tableNestingLevel === 0) extra.delete();
    const first = paras.items[0];
    if (first) created[created.length - 1] = { guid: first.uniqueLocalId, kind: "p", para: first };
    await ctx.sync();
    return;
  }
  holder.delete();
  await ctx.sync();
}

function normalizeEmpty(para: Word.Paragraph): void {
  para.styleBuiltIn = Word.BuiltInStyleName.normal;
  const font = para.getRange("Whole").font;
  if (Office.context.requirements.isSetSupported("WordApiDesktop", "1.3")) font.reset();
  font.highlightColor = null as unknown as string;
}

/* ───────── helpers ───────── */

async function snapshot(ctx: Word.RequestContext, ref: Ref): Promise<Snapshot> {
  const ox = wholeRange(ref).getOoxml();
  await ctx.sync();
  return { ooxml: ox.value, positions: [{ alias: ref.alias, index: 0 }], kind: ref.kind };
}

async function anchorOf(ctx: Word.RequestContext, state: WordState, ref: Ref): Promise<Anchor> {
  const n = await neighborsOf(ctx, state, ref);
  const anchor: Anchor = { container: "body" };
  if (n.prev) anchor.prev = n.prev;
  if (n.next) anchor.next = n.next;
  return anchor;
}

function createdAliases(state: WordState, created: Created[]): string[] {
  const now = Date.now();
  const guids = created.map((c) => (c.kind === "p" ? c.para.uniqueLocalId : c.first.uniqueLocalId));
  mark(state, guids);
  state.tracker.agentSaw(guids, now);
  return created.map((c, i) => state.aliases.aliasFor(guids[i]!, c.kind));
}

function mark(state: WordState, guids: string[]): void {
  state.own.mark(guids);
  state.tracker.agentSaw(guids, Date.now());
}
