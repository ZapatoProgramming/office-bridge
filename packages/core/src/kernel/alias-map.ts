export type AliasKind = "p" | "t";

/**
 * Short, session-scoped aliases (p12, t3) for long host ids (GUIDs).
 * Aliases are never reused within a session, so a stale alias can't silently point at another block.
 */
export class AliasMap {
  private readonly byAlias = new Map<string, string>();
  private readonly byGuid = new Map<string, string>();
  private readonly counters: Record<AliasKind, number> = { p: 0, t: 0 };

  aliasFor(guid: string, kind: AliasKind): string {
    const key = `${kind}:${guid}`;
    const existing = this.byGuid.get(key);
    if (existing) return existing;
    this.counters[kind] += 1;
    const alias = `${kind}${this.counters[kind]}`;
    this.byAlias.set(alias, guid);
    this.byGuid.set(key, alias);
    return alias;
  }

  /** The alias a guid already has, without creating one. */
  peek(guid: string, kind: AliasKind): string | undefined {
    return this.byGuid.get(`${kind}:${guid}`);
  }

  guidFor(alias: string): string | undefined {
    return this.byAlias.get(alias);
  }

  /**
   * Points an alias at a new guid: a block restored by undo gets its old alias back, and a block
   * Word gave a new guid keeps its alias. Another alias that held that guid is released, so two
   * aliases never resolve to the same block.
   */
  rebind(alias: string, newGuid: string): void {
    const kind = alias.charAt(0) as AliasKind;
    const old = this.byAlias.get(alias);
    if (old !== undefined) this.byGuid.delete(`${kind}:${old}`);
    const holder = this.byGuid.get(`${kind}:${newGuid}`);
    if (holder !== undefined && holder !== alias) this.byAlias.delete(holder);
    this.byAlias.set(alias, newGuid);
    this.byGuid.set(`${kind}:${newGuid}`, alias);
  }

  forget(alias: string): void {
    const kind = alias.charAt(0) as AliasKind;
    const guid = this.byAlias.get(alias);
    if (guid !== undefined) this.byGuid.delete(`${kind}:${guid}`);
    this.byAlias.delete(alias);
  }
}
