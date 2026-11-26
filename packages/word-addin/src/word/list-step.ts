export type ListKind = "bullet" | "number";

/**
 * How a new list_item paragraph joins a list.
 * - attach: join the list this insert is building (the previous block was an item of the same kind).
 * - continue_anchor: keep the list the paragraph inherited from the anchor, formatted as it is.
 * - start_new: leave any inherited list and start a new one.
 *
 * A paragraph inserted next to a list item inherits that list, so `inheritsList` alone doesn't mean
 * the agent asked to continue it: that only holds for the first block, next to the anchor.
 */
export function listStep(s: {
  kind: ListKind;
  /** Kind of the list this insert is building, if the previous block was a list item. */
  building?: ListKind;
  inheritsList: boolean;
  /** First block of the insert, right next to the anchor. */
  first: boolean;
  /** Kind of the inherited list at this item's level, when known. */
  inheritedKind?: ListKind;
}): "attach" | "continue_anchor" | "start_new" {
  if (s.building === s.kind) return "attach";
  if (s.building === undefined && s.inheritsList && s.first && s.inheritedKind === s.kind) return "continue_anchor";
  return "start_new";
}
