/** Pure helpers for undo placement (testable without Word). */

export interface Anchor {
  /** Alias of the block that was before the snapshot (p… or t…). */
  prev?: string;
  /** Alias of the block that was after it. */
  next?: string;
  container: string;
}

export type Placement = { alias: string; where: "After" | "Before" } | { container: string; where: "Start" };

export function chooseAnchor(a: Anchor, missing: ReadonlySet<string>): Placement {
  if (a.prev && !missing.has(a.prev)) return { alias: a.prev, where: "After" };
  if (a.next && !missing.has(a.next)) return { alias: a.next, where: "Before" };
  return { container: a.container, where: "Start" };
}

export interface Position {
  alias: string;
  /** Index of the paragraph (within the snapshot) that carries this alias. */
  index: number;
}

export function rebindPositions(positions: Position[], guids: string[]): Array<{ alias: string; guid: string }> {
  return positions.flatMap((p) => {
    const guid = guids[p.index];
    return guid ? [{ alias: p.alias, guid }] : [];
  });
}
