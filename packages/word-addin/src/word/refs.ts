import { BridgeError } from "@office-bridge/core";
import type { WordState } from "./state.js";

export type Ref =
  | { kind: "p"; alias: string; guid: string; para: Word.Paragraph }
  | { kind: "t"; alias: string; guid: string; para: Word.Paragraph; table: Word.Table };

/** Resolves aliases (p12, t3) to live Word objects. Fails with BLOCK_NOT_FOUND naming every missing id. */
export async function resolveRefs(
  ctx: Word.RequestContext,
  state: WordState,
  aliases: readonly string[],
): Promise<Map<string, Ref>> {
  const unique = [...new Set(aliases)];
  const unknown = unique.filter((a) => !state.aliases.guidFor(a));
  if (unknown.length) {
    throw new BridgeError("BLOCK_NOT_FOUND", `Unknown block id(s): ${unknown.join(", ")}.`, { details: { ids: unknown } });
  }

  const build = () =>
    unique.map((alias) => {
      const guid = state.aliases.guidFor(alias)!;
      const para = ctx.document.getParagraphByUniqueLocalId(guid);
      para.load("uniqueLocalId");
      const table = alias.startsWith("t") ? para.parentTableOrNullObject : undefined;
      table?.load("isNullObject");
      return { alias, guid, para, table };
    });

  const items = build();
  try {
    await ctx.sync();
  } catch {
    const gone: string[] = [];
    for (const alias of unique) {
      try {
        ctx.document.getParagraphByUniqueLocalId(state.aliases.guidFor(alias)!).load("uniqueLocalId");
        await ctx.sync();
      } catch {
        gone.push(alias);
      }
    }
    throw new BridgeError("BLOCK_NOT_FOUND", `Block(s) no longer in the document: ${(gone.length ? gone : unique).join(", ")}.`, {
      details: { ids: gone.length ? gone : unique },
    });
  }

  const out = new Map<string, Ref>();
  const notTables: string[] = [];
  for (const it of items) {
    if (it.table) {
      if (it.table.isNullObject) notTables.push(it.alias);
      else out.set(it.alias, { kind: "t", alias: it.alias, guid: it.guid, para: it.para, table: it.table });
    } else {
      out.set(it.alias, { kind: "p", alias: it.alias, guid: it.guid, para: it.para });
    }
  }
  if (notTables.length) {
    throw new BridgeError("BLOCK_NOT_FOUND", `Table(s) no longer in the document: ${notTables.join(", ")}.`, {
      details: { ids: notTables },
    });
  }
  return out;
}

export async function tryResolve(ctx: Word.RequestContext, state: WordState, alias: string): Promise<Ref | undefined> {
  try {
    return (await resolveRefs(ctx, state, [alias])).get(alias);
  } catch {
    return undefined;
  }
}

export function wholeRange(ref: Ref): Word.Range {
  return ref.kind === "p" ? ref.para.getRange("Whole") : ref.table.getRange("Whole");
}

/** Alias of the outermost block a paragraph belongs to: itself, or the table it sits in. */
async function blockAliasOf(ctx: Word.RequestContext, state: WordState, p: Word.Paragraph): Promise<string | undefined> {
  if (p.isNullObject) return undefined;
  if (p.tableNestingLevel > 0) {
    const first = p.parentTable.getCell(0, 0).body.paragraphs.getFirst();
    first.load("uniqueLocalId");
    await ctx.sync();
    return state.aliases.aliasFor(first.uniqueLocalId, "t");
  }
  return state.aliases.aliasFor(p.uniqueLocalId, "p");
}

/** The blocks right before and after a block, as aliases (for placing an undo later). */
export async function neighborsOf(
  ctx: Word.RequestContext,
  state: WordState,
  ref: Ref,
): Promise<{ prev?: string; next?: string }> {
  const prev = ref.kind === "p" ? ref.para.getPreviousOrNullObject() : ref.table.getParagraphBeforeOrNullObject();
  const next = ref.kind === "p" ? ref.para.getNextOrNullObject() : ref.table.getParagraphAfterOrNullObject();
  prev.load("isNullObject,uniqueLocalId,tableNestingLevel");
  next.load("isNullObject,uniqueLocalId,tableNestingLevel");
  await ctx.sync();
  const out: { prev?: string; next?: string } = {};
  const p = await blockAliasOf(ctx, state, prev);
  const n = await blockAliasOf(ctx, state, next);
  if (p) out.prev = p;
  if (n) out.next = n;
  return out;
}

export async function tableFirstGuid(ctx: Word.RequestContext, table: Word.Table): Promise<string> {
  const first = table.getCell(0, 0).body.paragraphs.getFirst();
  first.load("uniqueLocalId");
  await ctx.sync();
  return first.uniqueLocalId;
}
