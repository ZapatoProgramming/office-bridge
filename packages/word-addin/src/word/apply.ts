import {
  BridgeError,
  contentToRuns,
  toErrorPayload,
  type ApplyRequest,
  type ApplyResult,
  type Op,
} from "@office-bridge/core";
import type { Anchor, Position } from "./anchor.js";
import { resolveContainer } from "./containers.js";
import { neighborsOf, resolveRefs, wholeRange, type Ref } from "./refs.js";
import { revertRecord } from "./revert.js";
import type { WordState } from "./state.js";
import { alignmentOf, applyStyle } from "./style-map.js";
import type { OpUndo, RestoreItem, Snapshot, UndoRecord } from "./undo-record.js";
import { insertBlocks, writeRuns, type Created, type InsertPoint, type ListContext } from "./write.js";
import { followMoves, watchIds } from "./id-moves.js";
import { planTableUpdate } from "./table-plan.js";

const FOLLOW_QUIET_MS = 3000;

interface OpOutcome {
  undo: OpUndo;
  created: string[];
  touched: string[];
  count?: number;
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

      for (let i = 0; i < req.ops.length; i++) {
        try {
          const out = await execOp(ctx, state, req.ops[i]!, refs);
          record.ops.push(out.undo);
          record.touched.push(...out.touched);
          results.push(out.count !== undefined ? { created: out.created, count: out.count } : { created: out.created });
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
  return ops.flatMap((o) => {
    switch (o.op) {
      case "insert":
        return o.anchor ? [o.anchor] : [];
      case "update":
      case "update_table":
      case "replace":
        return [o.id];
      case "delete":
        return o.ids ?? [o.from!, o.to!];
      case "find_replace":
        return o.scope ? [o.scope.from, o.scope.to] : [];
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
    if (o.op === "delete") (o.ids ?? [o.from!, o.to!]).forEach((a) => check(a, o.force));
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
    if (o.op === "delete" && !o.force) (o.ids ?? [o.from!, o.to!]).forEach((a) => targets.add(a));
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

async function execOp(ctx: Word.RequestContext, state: WordState, op: Op, refs: Map<string, Ref>): Promise<OpOutcome> {
  switch (op.op) {
    case "insert":
      return execInsert(ctx, state, op, refs);
    case "update":
      return execUpdate(ctx, state, op, refs.get(op.id)!);
    case "update_table":
      return execUpdateTable(ctx, state, op, refs.get(op.id)!);
    case "replace":
      return execReplace(ctx, state, op, refs.get(op.id)!);
    case "delete":
      return op.ids ? execDeleteIds(ctx, state, op.ids.map((a) => refs.get(a)!)) : execDeleteRange(ctx, state, op, refs);
    case "find_replace":
      return execFindReplace(ctx, state, op, refs);
  }
}

/* ───────── insert ───────── */

async function execInsert(
  ctx: Word.RequestContext,
  state: WordState,
  op: Extract<Op, { op: "insert" }>,
  refs: Map<string, Ref>,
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
  const created = await insertBlocks(ctx, point, op.blocks, list);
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
): Promise<OpOutcome> {
  const anchor = await anchorOf(ctx, state, ref);
  const snap = await snapshot(ctx, ref);
  const point: InsertPoint =
    ref.kind === "p" ? { kind: "para", para: ref.para, where: "Before" } : { kind: "table", table: ref.table, where: "Before" };
  const created = await insertBlocks(ctx, point, op.blocks, { levelsSet: new Set() });
  if (ref.kind === "p") ref.para.delete();
  else ref.table.delete();
  await ctx.sync();
  const aliases = createdAliases(state, created);
  const last = created[created.length - 1];
  const out: OpOutcome = {
    undo: { remove: aliases, restore: [{ snapshot: snap, anchor }] },
    created: aliases,
    touched: aliases,
  };
  if (last) out.focus = last.kind === "p" ? last.para : last.first;
  return out;
}

/* ───────── delete ───────── */

async function execDeleteIds(ctx: Word.RequestContext, state: WordState, targets: Ref[]): Promise<OpOutcome> {
  const restore: RestoreItem[] = [];
  for (const ref of targets) restore.push({ snapshot: await snapshot(ctx, ref), anchor: await anchorOf(ctx, state, ref) });
  for (const ref of targets) {
    if (ref.kind === "p") ref.para.delete();
    else ref.table.delete();
  }
  await ctx.sync();
  mark(state, targets.map((r) => r.guid));
  return { undo: { remove: [], restore }, created: [], touched: [] };
}

async function execDeleteRange(
  ctx: Word.RequestContext,
  state: WordState,
  op: Extract<Op, { op: "delete" }>,
  refs: Map<string, Ref>,
): Promise<OpOutcome> {
  const from = refs.get(op.from!)!;
  const to = refs.get(op.to!)!;
  const range = wholeRange(from).expandTo(wholeRange(to));
  const paras = range.paragraphs;
  paras.load("items/uniqueLocalId");
  const ooxml = range.getOoxml();
  await ctx.sync();

  const guids = paras.items.map((p) => p.uniqueLocalId);
  if (!op.force) {
    const stale = guids.filter((g) => state.tracker.isStale(g));
    if (stale.length) {
      throw new BridgeError("STALE_BLOCK", "The user edited text inside that range since you last read it.", {
        details: { ids: [op.from, op.to] },
      });
    }
  }
  const positions = rangePositions(state, guids);
  const prev = (await neighborsOf(ctx, state, from)).prev;
  const next = (await neighborsOf(ctx, state, to)).next;
  const anchor: Anchor = { container: "body" };
  if (prev) anchor.prev = prev;
  if (next) anchor.next = next;

  range.delete();
  await ctx.sync();
  mark(state, guids);
  return {
    undo: { remove: [], restore: [{ snapshot: { ooxml: ooxml.value, positions, kind: "range" }, anchor }] },
    created: [],
    touched: [],
  };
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
