import { z } from "zod";
import { countPdfPages } from "../kernel/base64.js";
import { requireCapability } from "../kernel/capabilities.js";
import { BridgeError } from "../kernel/errors.js";
import type { DocEntry } from "../kernel/registry.js";
import { DocId } from "../hosts/word/model.js";
import { defineCommand, requireAbsolute, WithImages, type CommandContext } from "./types.js";

/**
 * Word renders a PDF from whichever window it considers current, so exports of different documents
 * must not interleave: one at a time, across every document.
 */
let exportChain: Promise<unknown> = Promise.resolve();

function serialized<T>(fn: () => Promise<T>): Promise<T> {
  const run = exportChain.then(fn, fn);
  exportChain = run.then(
    () => undefined,
    () => undefined,
  );
  return run;
}

/**
 * The PDF of this document, checked against Word's own page count for it: Word for Mac has been seen
 * exporting another open window instead. The add-in brings the document's window to the front first;
 * a mismatch is retried once and then refused, so a wrong PDF is never written.
 */
export async function exportChecked(ctx: CommandContext, entry: DocEntry): Promise<{ base64: string; pages: number }> {
  requireCapability(entry.hello.capabilities, "pdf", entry.hello.platform);
  return serialized(async () => {
    let last: { pdfPages: number; wordPages: number } | undefined;
    for (let attempt = 0; attempt < 2; attempt++) {
      const pdf = await ctx.registry.enqueue(entry, () => entry.host.exportPdf());
      const pdfPages = countPdfPages(pdf.base64);
      if (pdf.pages === undefined || pdfPages === 0 || pdf.pages === pdfPages) {
        return { base64: pdf.base64, pages: pdfPages || (pdf.pages ?? 0) };
      }
      last = { pdfPages, wordPages: pdf.pages };
      ctx.log("export_pdf.mismatch", { doc: entry.id, ...last, attempt });
    }
    throw new BridgeError(
      "HOST_ERROR",
      `Word exported a PDF of ${last!.pdfPages} pages, but ${entry.id} has ${last!.wordPages}: it rendered another open document. Nothing was written.`,
      {
        hint: "Ask the user to bring this document's window to the front in Word (or close other documents), then retry.",
        details: last,
      },
    );
  });
}

export const exportPdf = defineCommand({
  name: "export_pdf",
  description:
    "Render the document to PDF in memory. Without path it only returns the page count and size (nothing is " +
    "written), which is how to check a page limit. With an absolute path it writes the PDF there; an existing " +
    "file is only replaced with overwrite: true. To look at the pages, use render_pages.",
  input: z.object({
    doc: DocId.optional(),
    path: z.string().optional().describe("Absolute destination path of the PDF"),
    overwrite: z.boolean().default(false),
  }),
  async run(ctx, input) {
    const entry = ctx.registry.resolve(input.doc);
    if (input.path !== undefined) requireAbsolute(input.path, "path");
    const pdf = await exportChecked(ctx, entry);
    const bytes = Math.floor((pdf.base64.replace(/=+$/, "").length * 3) / 4);
    if (input.path !== undefined) {
      await ctx.files.writeBase64(input.path, pdf.base64, { overwrite: input.overwrite });
      return { doc: entry.id, pages: pdf.pages, bytes, path: input.path };
    }
    return { doc: entry.id, pages: pdf.pages, bytes };
  },
});

const MAX_PAGES = 8;

export const renderPages = defineCommand({
  name: "render_pages",
  description:
    `Show pages of the document as images, as Word lays them out (at most ${MAX_PAGES} per call), to check ` +
    "layout: figures, tables split across pages, blank pages, what fits. Nothing is written to disk. " +
    "To know which page a block is on, read_document with pages: true is cheaper.",
  input: z.object({
    doc: DocId.optional(),
    from: z.number().int().min(1).default(1).describe("First page (1-based)"),
    to: z.number().int().min(1).optional().describe(`Last page; defaults to from + ${MAX_PAGES - 1}`),
    width: z.number().int().min(300).max(1600).default(900).describe("Image width in pixels"),
  }),
  async run(ctx, input) {
    const entry = ctx.registry.resolve(input.doc);
    const last = input.to ?? input.from + MAX_PAGES - 1;
    if (last < input.from) throw new BridgeError("INVALID_OP", "to must be at least from.");
    if (last - input.from + 1 > MAX_PAGES) {
      throw new BridgeError("INVALID_OP", `At most ${MAX_PAGES} pages per call; ask for a smaller range.`);
    }
    const pdf = await exportChecked(ctx, entry);
    if (input.from > pdf.pages) {
      throw new BridgeError("INVALID_OP", `The document has ${pdf.pages} pages.`, { details: { pages: pdf.pages } });
    }
    const out = await ctx.renderer.render(pdf.base64, { first: input.from, last, widthPx: input.width });
    const shown = out.images.length;
    return new WithImages(
      { doc: entry.id, pages: out.pages, shown: shown ? [input.from, input.from + shown - 1] : [] },
      out.images.map((base64) => ({ base64, mimeType: "image/png" })),
    );
  },
});
