import type { WordState } from "./state.js";

/**
 * Listens for the user's own edits and selection changes, so the agent never overwrites text typed
 * after its last read (STALE_BLOCK) and doesn't yank the cursor while the user works (follow).
 */
export async function startTracking(state: WordState): Promise<void> {
  const onParagraphs = async (args: Word.ParagraphChangedEventArgs | Word.ParagraphDeletedEventArgs) => {
    const now = Date.now();
    const mine = args.uniqueLocalIds.filter((id) => !state.own.isOwn(id, now));
    if (mine.length) state.tracker.userEdited(mine, now);
  };
  await Word.run(async (ctx) => {
    ctx.document.onParagraphChanged.add(onParagraphs);
    ctx.document.onParagraphDeleted.add(onParagraphs);
    await ctx.sync();
  });
  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => {
    if (!state.own.isOwnSelection()) state.tracker.userActivity(Date.now());
  });
}
