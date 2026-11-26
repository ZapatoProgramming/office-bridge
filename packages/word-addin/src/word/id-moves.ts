import type { AliasMap, ChangeTracker } from "@office-bridge/core";
import type { WordState } from "./state.js";

/**
 * Word for Mac keeps a paragraph's uniqueLocalId on its paragraph mark. Inserting a paragraph
 * after it moves that id to the new paragraph and gives the old one a fresh id; so does inserting
 * at the end of a body, or after the last paragraph. Office.js proxies follow the text, so we read
 * the ids of the paragraphs at risk before an insert and again after it, and move their aliases.
 */

export interface Watched {
  alias: string;
  before: string;
  after: string;
}

/** Moves each watched alias, and what the tracker knows about it, to its block's new id. Returns the new ids. */
export function followMoves(aliases: AliasMap, tracker: ChangeTracker, watched: readonly Watched[]): string[] {
  const moved = watched.filter((w) => w.after !== w.before && aliases.guidFor(w.alias) === w.before);
  for (const w of moved) {
    aliases.rebind(w.alias, w.after);
    tracker.moved(w.before, w.after);
  }
  return moved.map((w) => w.after);
}

/**
 * Call before inserting next to `paras`; await the returned function after the insert and before
 * naming the created blocks, so an id Word moved onto a new block isn't taken for the old one.
 */
export async function watchIds(
  ctx: Word.RequestContext,
  state: WordState,
  paras: ReadonlyArray<{ para: Word.Paragraph; guid?: string }>,
): Promise<() => Promise<void>> {
  if (!paras.length) return async () => {};
  const unknown = paras.filter((p) => p.guid === undefined);
  if (unknown.length) {
    for (const p of unknown) p.para.load("uniqueLocalId");
    await ctx.sync();
  }
  const before = paras.map((p) => p.guid ?? p.para.uniqueLocalId);
  return async () => {
    for (const p of paras) p.para.load("uniqueLocalId");
    await ctx.sync();
    const watched = paras.flatMap((p, i) => {
      const alias = state.aliases.peek(before[i]!, "p");
      return alias ? [{ alias, before: before[i]!, after: p.para.uniqueLocalId }] : [];
    });
    state.own.mark(followMoves(state.aliases, state.tracker, watched));
  };
}
