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
      const base64 = await exportPdfBase64();
      let pages: number | undefined;
      if (state.caps.pages) pages = await Word.run((ctx) => pageCount(ctx)).catch(() => undefined);
      return { base64, pages: pages ?? countPdfPages(base64) };
    },
    getMetadata: () => Word.run((ctx) => getMetadata(ctx)),
    setMetadata: (key, value) => Word.run((ctx) => setMetadata(ctx, state, key, value)),
    clearMetadata: () => Word.run((ctx) => clearMetadata(ctx)),
    save: () =>
      Word.run(async (ctx) => {
        ctx.document.save();
        await ctx.sync();
      }),
    runScript: (code) => runScript(code),
    createDocument: (req) => createDocument(req),
    loadBase: (req) => loadBase(req),
  };
}
