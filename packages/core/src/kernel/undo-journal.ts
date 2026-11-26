import { BridgeError } from "./errors.js";

export interface JournalEntry<R> {
  batchId: string;
  record: R;
}

/**
 * Per-document stack of undo records for agent batches. Records are opaque here:
 * only the host that produced one knows how to revert it.
 */
export class UndoJournal<R> {
  private stack: JournalEntry<R>[] = [];
  private barrierReason: string | undefined;

  constructor(private readonly maxDepth = 20) {}

  get size(): number {
    return this.stack.length;
  }

  push(batchId: string, record: R): void {
    this.stack.push({ batchId, record });
    if (this.stack.length > this.maxDepth) this.stack.shift();
  }

  /** The most recent batch that can still be undone. Throws UNDO_UNAVAILABLE when there is none. */
  peek(): JournalEntry<R> {
    const top = this.stack[this.stack.length - 1];
    if (top) return top;
    const message = this.barrierReason
      ? `Earlier batches can't be undone: ${this.barrierReason} ran after them and changed the document in ways that can't be tracked.`
      : "No agent batch to undo in this document.";
    throw new BridgeError("UNDO_UNAVAILABLE", message);
  }

  pop(): void {
    this.stack.pop();
  }

  /** Blocks undo of everything before this point (used after untracked changes such as run_officejs). */
  barrier(reason: string): void {
    this.stack = [];
    this.barrierReason = reason;
  }
}
