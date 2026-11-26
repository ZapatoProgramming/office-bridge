import { AliasMap, ChangeTracker, type Capabilities } from "@office-bridge/core";

/**
 * Tells our own edits apart from the user's. Paragraph and selection events arrive asynchronously and
 * don't say who caused them, so: everything during a batch (plus a short grace period) is ours, and so
 * is anything on a paragraph we touched in the last couple of seconds.
 */
export class OwnEdits {
  private busyUntil = 0;
  private readonly marks = new Map<string, number>();
  private selectUntil = 0;

  begin(): void {
    this.busyUntil = Number.POSITIVE_INFINITY;
  }

  end(graceMs = 1500): void {
    this.busyUntil = Date.now() + graceMs;
  }

  mark(guids: readonly string[], ms = 2500): void {
    const until = Date.now() + ms;
    for (const g of guids) this.marks.set(g, until);
  }

  isOwn(guid: string, now = Date.now()): boolean {
    return now < this.busyUntil || (this.marks.get(guid) ?? 0) > now;
  }

  selecting(ms = 1000): void {
    this.selectUntil = Date.now() + ms;
  }

  isOwnSelection(now = Date.now()): boolean {
    return now < this.selectUntil || now < this.busyUntil;
  }
}

export interface WordState {
  aliases: AliasMap;
  tracker: ChangeTracker;
  own: OwnEdits;
  caps: Capabilities;
  /** Agent metadata changed since Word last reported the document as saved. */
  metadataTouched: boolean;
}

export function createState(caps: Capabilities): WordState {
  return { aliases: new AliasMap(), tracker: new ChangeTracker(), own: new OwnEdits(), caps, metadataTouched: false };
}
