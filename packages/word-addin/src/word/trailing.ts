/**
 * Word won't let a table or a page break end a container. Inserting one after the last paragraph
 * adds an empty paragraph after it (styled like the anchor), and the next blocks would land before
 * that paragraph, leaving it behind. We write the next block into it instead.
 *
 * True when the paragraph right after the inserted table or break is one Word just added: it is
 * empty, and it isn't the paragraph that followed the insertion point before (`nextBefore`, null at
 * the end of the container; undefined when we didn't look).
 */
export function isAddedTrailing(s: { nextBefore: string | null | undefined; after?: { id: string; text: string } }): boolean {
  if (s.nextBefore === undefined || !s.after || s.after.text !== "") return false;
  return s.nextBefore === null || s.after.id !== s.nextBefore;
}
