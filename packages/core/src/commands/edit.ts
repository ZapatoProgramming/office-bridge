import { z } from "zod";
import { ApplyEditsInput, DocId, type Op, type WriteBlock } from "../hosts/word/model.js";
import { validateBatch } from "../hosts/word/validate.js";
import { defineCommand, PartialFailure, requireAbsolute, type FileAccess } from "./types.js";

export const applyEdits = defineCommand({
  name: "apply_edits",
  description:
    "Apply a batch of edits to the open document; the user sees them happen in Word. Operations: " +
    "insert (before/after a block id, or start/end of a container), update (text/runs/md, style, align; keeps the id), " +
    "update_table (cells of a table, keeping its formatting; rows or cells), " +
    "replace (a block by new blocks), delete (ids, or a from/to range), find_replace, " +
    "copy and move (blocks with all their formatting, e.g. a table to an appendix). " +
    "Blocks: heading, paragraph, list_item (continue_list joins an existing list), table, image (align), " +
    "equation (LaTeX or OMML), page_break; inline equations go in md as $…$ or as runs with math: true. " +
    "New blocks take only the formatting you give, never the anchor's highlight or bold. Deleting what separates " +
    "two tables keeps one empty paragraph (kept_empty) so they don't merge. " +
    "Group related changes into one call. The whole batch is validated before anything changes; with " +
    "on_error rollback (default) a failure mid-batch reverts it. Edits to blocks the user changed since your " +
    "last read fail with STALE_BLOCK. Returns batch_id and the ids of created blocks. " +
    "Use the document's styles (list_styles); a missing style is an error, never silently replaced.",
  input: ApplyEditsInput,
  async run(ctx, input) {
    const entry = ctx.registry.resolve(input.doc);
    const styles = usesStyles(input.ops) ? await entry.host.listStyles() : [];
    validateBatch(input.ops, styles);
    const ops = await resolveImages(input.ops, ctx.files);
    const batchId = entry.nextBatch();

    const res = await ctx.registry.enqueue(entry, () =>
      entry.host.apply({ ops, follow: input.follow, on_error: input.on_error }),
    );
    if (res.applied > 0 && !res.rolled_back && res.record !== undefined) entry.journal.push(batchId, res.record);

    const payload: Record<string, unknown> = {
      doc: entry.id,
      batch_id: res.applied > 0 && !res.rolled_back ? batchId : null,
      applied: res.applied,
      results: res.results,
    };
    if (res.follow_skipped) payload.follow_skipped = true;
    if (res.error) {
      payload.failed_op = res.failed_op;
      payload.error = res.error;
      payload.rolled_back = res.rolled_back ?? false;
      return new PartialFailure(payload);
    }
    return payload;
  },
});

export const undoLastBatch = defineCommand({
  name: "undo_last_batch",
  description:
    "Undo the most recent agent batch (apply_edits) in this document, in one step. Call repeatedly to go back " +
    "batch by batch. Fails with STALE_BLOCK if the user edited blocks that batch touched; ask before using force.",
  input: z.object({
    doc: DocId.optional(),
    force: z.boolean().default(false).describe("Undo even over blocks the user edited afterwards"),
  }),
  async run(ctx, input) {
    const entry = ctx.registry.resolve(input.doc);
    return ctx.registry.enqueue(entry, async () => {
      const top = entry.journal.peek();
      const res = await entry.host.revert({ record: top.record, force: input.force });
      entry.journal.pop();
      return { doc: entry.id, undone: top.batchId, ...res };
    });
  },
});

function usesStyles(ops: readonly Op[]): boolean {
  const blockUses = (blocks: readonly WriteBlock[]) =>
    blocks.some(
      (b) =>
        ("style" in b && b.style !== undefined) ||
        ("runs" in b && (b.runs ?? []).some((r) => r.char_style !== undefined)) ||
        (b.type === "table" && b.rows.some((row) => row.some((c) => (c.runs ?? []).some((r) => r.char_style)))),
    );
  return ops.some((o) => {
    switch (o.op) {
      case "insert":
      case "replace":
        return blockUses(o.blocks);
      case "update":
        return o.style !== undefined || (o.runs ?? []).some((r) => r.char_style !== undefined);
      case "update_table":
        return [...(o.rows ?? []).flat(), ...(o.cells ?? [])].some((c) => (c.runs ?? []).some((r) => r.char_style !== undefined));
      default:
        return false;
    }
  });
}

/** Image blocks may point at local files; the add-in can't read disk, so send their bytes. */
async function resolveImages(ops: readonly Op[], files: FileAccess): Promise<Op[]> {
  const resolveBlocks = async (blocks: WriteBlock[]): Promise<WriteBlock[]> =>
    Promise.all(
      blocks.map(async (b) => {
        if (b.type !== "image" || !("path" in b.source)) return b;
        requireAbsolute(b.source.path, "image source.path");
        return { ...b, source: { base64: await files.readBase64(b.source.path) } };
      }),
    );
  return Promise.all(
    ops.map(async (o) =>
      o.op === "insert" || o.op === "replace" ? { ...o, blocks: await resolveBlocks(o.blocks) } : o,
    ),
  );
}
