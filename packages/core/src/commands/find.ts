import { z } from "zod";
import { requireCapability } from "../kernel/capabilities.js";
import { BridgeError } from "../kernel/errors.js";
import { Container, DocId, type ReadBlock } from "../hosts/word/model.js";
import { defineCommand } from "./types.js";

export interface FindMatch {
  id: string;
  type: ReadBlock["type"];
  /** Table cell, 0-based. */
  row?: number;
  col?: number;
  match: string;
  context: string;
  page?: number;
}

const CONTEXT = 40;
const PAGE_SIZE = 1000;

/** Text of each searchable part of a block: one for a paragraph, one per cell for a table. */
export function searchableParts(b: ReadBlock): Array<{ text: string; row?: number; col?: number }> {
  switch (b.type) {
    case "heading":
    case "paragraph":
    case "list_item":
      return [{ text: b.text ?? (b.runs ?? []).map((r) => r.text).join("") }];
    case "table":
      return b.rows.flatMap((row, r) => row.map((cell, c) => ({ text: cell.text, row: r, col: c })));
    case "equation":
      return [{ text: b.latex }];
    case "image":
      return b.alt_text ? [{ text: b.alt_text }] : [];
    default:
      return [];
  }
}

export function buildPattern(pattern: string, opts: { regex: boolean; matchCase: boolean; wholeWord: boolean }): RegExp {
  let source = opts.regex ? pattern : pattern.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  if (opts.wholeWord) source = `(?<![\\p{L}\\p{N}_])(?:${source})(?![\\p{L}\\p{N}_])`;
  try {
    return new RegExp(source, `g${opts.matchCase ? "" : "i"}u`);
  } catch (e) {
    throw new BridgeError("INVALID_OP", `Invalid regular expression: ${(e as Error).message}`, {
      hint: "Use JavaScript regex syntax, or pass regex: false to search for the literal text.",
    });
  }
}

export function findIn(blocks: readonly ReadBlock[], re: RegExp, limit: number): { matches: FindMatch[]; total: number } {
  const matches: FindMatch[] = [];
  let total = 0;
  for (const b of blocks) {
    for (const part of searchableParts(b)) {
      re.lastIndex = 0;
      for (let m = re.exec(part.text); m; m = re.exec(part.text)) {
        if (m[0] === "") {
          re.lastIndex++;
          continue;
        }
        total++;
        if (matches.length < limit) {
          const start = Math.max(0, m.index - CONTEXT);
          const end = Math.min(part.text.length, m.index + m[0].length + CONTEXT);
          const hit: FindMatch = {
            id: b.id,
            type: b.type,
            match: m[0],
            context: `${start > 0 ? "…" : ""}${part.text.slice(start, end)}${end < part.text.length ? "…" : ""}`,
          };
          if (part.row !== undefined) {
            hit.row = part.row;
            hit.col = part.col!;
          }
          if (b.page !== undefined) hit.page = b.page;
          matches.push(hit);
        }
      }
    }
  }
  return { matches, total };
}

export const find = defineCommand({
  name: "find",
  description:
    "Search the document's text, including table cells and equations (as LaTeX), and get the ids of the blocks " +
    "that match (with row/col for cells) and some context around each match. Literal text by default; " +
    "regex: true takes a JavaScript regular expression, e.g. \"(Tabla|Figura) \\\\d+\". Doesn't change anything " +
    "and doesn't count as reading those blocks: read_document them before editing.",
  input: z.object({
    doc: DocId.optional(),
    pattern: z.string().min(1),
    regex: z.boolean().default(false),
    match_case: z.boolean().default(false),
    whole_word: z.boolean().default(false),
    container: Container.default("body"),
    from: z.string().optional().describe("Search from this block id"),
    to: z.string().optional().describe("Up to this block id"),
    pages: z.boolean().default(false).describe("Add the page of each match (Word desktop)"),
    limit: z.number().int().min(1).max(500).default(100),
  }),
  async run(ctx, input) {
    const entry = ctx.registry.resolve(input.doc);
    if (input.pages) requireCapability(entry.hello.capabilities, "pages", entry.hello.platform);
    const re = buildPattern(input.pattern, { regex: input.regex, matchCase: input.match_case, wholeWord: input.whole_word });

    const blocks: ReadBlock[] = [];
    let from = input.from;
    for (;;) {
      const req = {
        container: input.container,
        detail: "text" as const,
        limit: PAGE_SIZE,
        pages: input.pages,
        mark_seen: false,
        ...(from !== undefined ? { from } : {}),
        ...(input.to !== undefined ? { to: input.to } : {}),
      };
      const page = await ctx.registry.enqueue(entry, () => entry.host.read(req));
      blocks.push(...page.blocks);
      if (!page.next) break;
      from = page.next;
    }
    const { matches, total } = findIn(blocks, re, input.limit);
    const out: Record<string, unknown> = { doc: entry.id, count: total, matches };
    if (total > matches.length) out.truncated = true;
    return out;
  },
});
