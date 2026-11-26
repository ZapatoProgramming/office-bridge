import { z } from "zod";
import { countPdfPages } from "../kernel/base64.js";
import { requireCapability } from "../kernel/capabilities.js";
import { DocId } from "../hosts/word/model.js";
import { defineCommand, requireAbsolute } from "./types.js";

export const exportPdf = defineCommand({
  name: "export_pdf",
  description:
    "Render the document to PDF in memory. Without path it only returns the page count and size (nothing is " +
    "written), which is how to check a page limit. With an absolute path it writes the PDF there; an existing " +
    "file is only replaced with overwrite: true.",
  input: z.object({
    doc: DocId.optional(),
    path: z.string().optional().describe("Absolute destination path of the PDF"),
    overwrite: z.boolean().default(false),
  }),
  async run(ctx, input) {
    const entry = ctx.registry.resolve(input.doc);
    if (input.path !== undefined) requireAbsolute(input.path, "path");
    requireCapability(entry.hello.capabilities, "pdf", entry.hello.platform);

    const pdf = await ctx.registry.enqueue(entry, () => entry.host.exportPdf());
    const pages = pdf.pages ?? countPdfPages(pdf.base64);
    const bytes = Math.floor((pdf.base64.replace(/=+$/, "").length * 3) / 4);
    if (input.path !== undefined) {
      await ctx.files.writeBase64(input.path, pdf.base64, { overwrite: input.overwrite });
      return { doc: entry.id, pages, bytes, path: input.path };
    }
    return { doc: entry.id, pages, bytes };
  },
});
