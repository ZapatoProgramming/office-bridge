import type { Anchor, Position } from "./anchor.js";

/** OOXML of one or more blocks, taken before the agent changed or removed them. Lives in memory only. */
export interface Snapshot {
  ooxml: string;
  /** Which restored paragraph gets which alias back. */
  positions: Position[];
  kind: "p" | "t" | "range";
}

export interface RestoreItem {
  snapshot: Snapshot;
  anchor: Anchor;
  /** Set for blocks that still exist (update, find_replace): restore their content in place. */
  inPlace?: string;
  /**
   * Set when the op wrote into the only, empty paragraph of this container. Undo removes what the
   * op created and restores the snapshot into the paragraph Word keeps (a body is never empty).
   */
  sole?: string;
}

export interface OpUndo {
  /** Blocks the op created; undo deletes them. */
  remove: string[];
  /** Blocks the op changed or removed; undo puts them back, in this order. */
  restore: RestoreItem[];
}

/** The opaque record the daemon keeps per batch. Only this add-in instance can apply it. */
export interface UndoRecord {
  appliedAt: number;
  ops: OpUndo[];
  /** Every alias the batch created or changed, for the STALE_BLOCK check before undo. */
  touched: string[];
}

export function isUndoRecord(v: unknown): v is UndoRecord {
  const r = v as Partial<UndoRecord> | undefined;
  return !!r && typeof r.appliedAt === "number" && Array.isArray(r.ops) && Array.isArray(r.touched);
}
