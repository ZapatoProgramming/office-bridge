import { z } from "zod";
import { requireCapability } from "../kernel/capabilities.js";
import { DocId, ReadDocumentInput } from "../hosts/word/model.js";
import { defineCommand } from "./types.js";

export const readDocument = defineCommand({
  name: "read_document",
  description:
    "Read blocks (headings, paragraphs, list items, tables, images, equations, opaque objects) with their ids and " +
    "styles. Start large documents with detail outline, then read ranges with from/to. detail full adds inline " +
    "formatting (bold, highlight, color…), alignment, indents and table cell formatting, and is slow: use it for small " +
    "ranges. pages: true adds the page each block starts on. Equations read as LaTeX (runs with math: true, or " +
    "equation blocks). list_id tells which list items share a list. Ids are valid only during this Word session. " +
    "container selects body (default), header:<section>:<primary|first|even> or footer:<…>.",
  input: ReadDocumentInput,
  async run(ctx, input) {
    const { doc, ...req } = input;
    const entry = ctx.registry.resolve(doc);
    if (req.pages) requireCapability(entry.hello.capabilities, "pages", entry.hello.platform);
    const result = await ctx.registry.enqueue(entry, () => entry.host.read(req));
    return { doc: entry.id, ...result };
  },
});

export const listStyles = defineCommand({
  name: "list_styles",
  description:
    "List the paragraph, character, table and list styles available in the document. Prefer these styles over " +
    "direct formatting. Built-in ids such as Heading1, Quote or TableGrid are also accepted in any language.",
  input: z.object({ doc: DocId.optional() }),
  async run(ctx, input) {
    const entry = ctx.registry.resolve(input.doc);
    const styles = await ctx.registry.enqueue(entry, () => entry.host.listStyles());
    return { doc: entry.id, styles };
  },
});
