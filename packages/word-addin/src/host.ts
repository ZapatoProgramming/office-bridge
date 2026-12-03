import { BridgeError, countPdfPages, type DocumentHost } from "@office-bridge/core";
import { applyBatch } from "./word/apply.js";
import { createDocument, loadBase } from "./word/document.js";
import { docInfo } from "./word/info.js";
import { clearMetadata, getMetadata, setMetadata } from "./word/metadata.js";
import { exportPdfBase64, pageCount } from "./word/pdf.js";
import { readBlocks } from "./word/read.js";
import { revertRecord } from "./word/revert.js";
import { runScript } from "./word/script.js";
import type { WordState } from "./word/state.js";
import { listStyles } from "./word/styles.js";
import { isUndoRecord } from "./word/undo-record.js";

/** The Office.js implementation of the core DocumentHost port. */
export function createWordHost(state: WordState): DocumentHost {
  return {
    info: () => Word.run((ctx) => docInfo(ctx, state)),
    read: (req) => Word.run((ctx) => readBlocks(ctx, state, req)),
    listStyles: () => Word.run((ctx) => listStyles(ctx)),
    apply: (req) => applyBatch(state, req),
    revert: ({ record, force }) => {
      if (!isUndoRecord(record)) throw new BridgeError("UNDO_UNAVAILABLE", "This undo record doesn't belong to this panel.");
      return Word.run(async (ctx) => {
        state.own.begin();
        try {
          return await revertRecord(ctx, state, record, force);
        } finally {
          state.own.end();
        }
      });
    },
    exportPdf: async () => {
      // Word for Mac renders the PDF from its front window: bring this document's window there first.
      if (state.caps.activate) {
        await Word.run(async (ctx) => {
          ctx.document.activate();
          await ctx.sync();
        }).catch(() => undefined);
        await new Promise((r) => setTimeout(r, 400));
      }
      const base64 = await exportPdfBase64();
      let pages: number | undefined;
      if (state.caps.pages) pages = await Word.run((ctx) => pageCount(ctx)).catch(() => undefined);
      return { base64, pages: pages ?? countPdfPages(base64) };
    },
    getMetadata: () => Word.run((ctx) => getMetadata(ctx)),
    setMetadata: (key, value) => Word.run((ctx) => setMetadata(ctx, state, key, value)),
    clearMetadata: () => Word.run((ctx) => clearMetadata(ctx)),
    save: (req) =>
      Word.run(async (ctx) => {
        // The name only reaches Word's dialog for a document never saved (WordApi 1.5).
        if (req?.name && state.caps.insertFile) ctx.document.save(Word.SaveBehavior.save, req.name);
        else ctx.document.save();
        await ctx.sync();
      }),
    runScript: async (code) => {
      // What the script changes is the agent's doing, not the user's: no STALE_BLOCK afterwards.
      state.own.begin();
      try {
        return await runScript(code);
      } finally {
        state.own.end();
      }
    },
    createDocument: (req) => createDocument(req),
    loadBase: (req) => loadBase(req),
  };
}
