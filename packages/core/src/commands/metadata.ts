import { z } from "zod";
import { DocId } from "../hosts/word/model.js";
import { defineCommand } from "./types.js";

const Key = z
  .string()
  .min(1)
  .max(100)
  .regex(/^[\w.:-]+$/, "Use letters, digits, _ . : -");

export const getMetadata = defineCommand({
  name: "get_metadata",
  description:
    "Read agent metadata stored invisibly inside the document (for example writing_style). " +
    "Without key, returns every entry.",
  input: z.object({ doc: DocId.optional(), key: Key.optional() }),
  async run(ctx, input) {
    const entry = ctx.registry.resolve(input.doc);
    const all = await ctx.registry.enqueue(entry, () => entry.host.getMetadata());
    if (input.key !== undefined) return { doc: entry.id, key: input.key, value: all[input.key] ?? null };
    return { doc: entry.id, metadata: all };
  },
});

export const setMetadata = defineCommand({
  name: "set_metadata",
  description:
    "Store agent metadata inside the document, invisible to readers. It travels with the file and persists " +
    "when the document is saved. Value is a string (JSON is fine); null deletes the key.",
  input: z.object({
    doc: DocId.optional(),
    key: Key,
    value: z.union([z.string().max(100_000), z.null()]),
  }),
  async run(ctx, input) {
    const entry = ctx.registry.resolve(input.doc);
    await ctx.registry.enqueue(entry, () => entry.host.setMetadata(input.key, input.value));
    return { doc: entry.id, key: input.key, stored: input.value !== null, persists_when_saved: true };
  },
});
