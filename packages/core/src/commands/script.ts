import { z } from "zod";
import { BridgeError } from "../kernel/errors.js";
import { DocId } from "../hosts/word/model.js";
import { defineCommand } from "./types.js";

export const runOfficeJs = defineCommand({
  name: "run_officejs",
  description:
    "Escape hatch: run Office.js code inside Word for something no other tool covers. The code is the body of " +
    "an async function receiving `context` (a Word.RequestContext) and `Word`; call `await context.sync()` " +
    "yourself and return a JSON-serializable value. It is logged, it can't be undone with undo_last_batch, and " +
    "earlier batches stop being undoable. What it changes counts as your edit (no STALE_BLOCK afterwards), but " +
    "re-read the blocks before editing them with apply_edits. Prefer apply_edits whenever it can do the job.",
  input: z.object({
    doc: DocId.optional(),
    code: z.string().min(1).max(50_000),
    reason: z.string().min(1).describe("Why no other tool covers this (logged)"),
  }),
  async run(ctx, input) {
    if (!ctx.config.allowScripts) {
      throw new BridgeError("UNSUPPORTED", "run_officejs is disabled (allowScripts: false in ~/.office-bridge/config.json).");
    }
    const entry = ctx.registry.resolve(input.doc);
    ctx.log("run_officejs", { doc: entry.id, reason: input.reason, code: input.code });
    return ctx.registry.enqueue(entry, async () => {
      try {
        const result = await entry.host.runScript(input.code);
        return { doc: entry.id, result: result ?? null };
      } finally {
        entry.journal.barrier("run_officejs");
      }
    });
  },
});
