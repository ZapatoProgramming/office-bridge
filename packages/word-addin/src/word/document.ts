import type { ContentMode } from "@office-bridge/core";
import { METADATA_NS } from "./metadata-xml.js";

const HEADING_RE = /^Heading[1-9]$/;

/** Applies a content mode to a freshly loaded base: keep everything, keep headings only, or keep nothing. */
export async function trimBody(ctx: Word.RequestContext, body: Word.Body, mode: ContentMode): Promise<void> {
  if (mode === "keep") return;
  if (mode === "clear") {
    body.clear();
    await ctx.sync();
    return;
  }
  const tables = body.tables;
  tables.load("items/nestingLevel");
  await ctx.sync();
  tables.items.filter((t) => t.nestingLevel === 1).forEach((t) => t.delete());
  await ctx.sync();
  const paras = body.paragraphs;
  paras.load("items/styleBuiltIn,items/tableNestingLevel");
  await ctx.sync();
  const doomed = paras.items.filter((p) => p.tableNestingLevel === 0 && !HEADING_RE.test(String(p.styleBuiltIn)));
  // Word keeps at least one paragraph; never try to delete every one.
  const keepsSome = doomed.length < paras.items.length;
  (keepsSome ? doomed : doomed.slice(1)).forEach((p) => p.delete());
  await ctx.sync();
}

/** New window from an optional base. Nothing touches disk; the base's agent metadata is dropped. */
export async function createDocument(req: { base64?: string; content: ContentMode }): Promise<void> {
  await Word.run(async (ctx) => {
    const doc = ctx.application.createDocument(req.base64);
    if (req.base64) {
      await trimBody(ctx, doc.body, req.content);
      try {
        const parts = doc.customXmlParts.getByNamespace(METADATA_NS);
        parts.load("items");
        await ctx.sync();
        parts.items.forEach((p) => p.delete());
        await ctx.sync();
      } catch {
        // Older builds can't edit custom XML before opening; the daemon clears it once the panel connects.
      }
    }
    doc.open();
    await ctx.sync();
  });
}

/** Loads a base into this (empty) document: styles, theme, headers and footers come with it. */
export async function loadBase(req: { base64: string; content: ContentMode }): Promise<void> {
  await Word.run(async (ctx) => {
    ctx.document.insertFileFromBase64(req.base64, "Replace", {
      importStyles: true,
      importTheme: true,
      importParagraphSpacing: true,
      importPageColor: true,
      importDifferentOddEvenPages: true,
      importCustomXmlParts: false,
      importCustomProperties: false,
      importChangeTrackingMode: false,
    });
    await ctx.sync();
    await trimBody(ctx, ctx.document.body, req.content);
  });
}
