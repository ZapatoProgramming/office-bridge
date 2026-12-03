/**
 * Word merges two tables that end up next to each other. Pure planning (testable without Word):
 * given the blocks about to be deleted and their neighbors before the delete, which paragraphs must
 * stay, emptied, so no two tables touch.
 */

export interface DeleteTarget {
  alias: string;
  kind: "p" | "t";
  /** Alias of the block before it (p… or t…), if any. */
  prev?: string;
  /** Alias of the block after it, if any. */
  next?: string;
}

const isTable = (alias: string | undefined) => alias !== undefined && alias.startsWith("t");

/**
 * Groups the targets into runs of consecutive blocks. When a run sits between two tables, its last
 * paragraph is kept. Returns the aliases to keep.
 */
export function keepBetweenTables(targets: readonly DeleteTarget[]): string[] {
  const byAlias = new Map(targets.map((t) => [t.alias, t]));
  const keep: string[] = [];
  const seen = new Set<string>();
  for (const start of byAlias.values()) {
    if (start.prev !== undefined && byAlias.has(start.prev)) continue; // not the first of its run
    const run: DeleteTarget[] = [];
    for (let cur: DeleteTarget | undefined = start; cur && !seen.has(cur.alias); cur = cur.next ? byAlias.get(cur.next) : undefined) {
      seen.add(cur.alias);
      run.push(cur);
    }
    const last = run[run.length - 1]!;
    if (!isTable(start.prev) || !isTable(last.next)) continue;
    const para = [...run].reverse().find((t) => t.kind === "p");
    if (para) keep.push(para.alias);
  }
  return keep;
}

/** True when removing a paragraph with these neighbors would join two tables. */
export function joinsTables(prevIsTable: boolean, nextIsTable: boolean): boolean {
  return prevIsTable && nextIsTable;
}
