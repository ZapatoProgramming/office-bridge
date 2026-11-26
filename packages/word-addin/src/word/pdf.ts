import { BridgeError } from "@office-bridge/core";

const SLICE = 4 * 1024 * 1024;

/** The whole document rendered to PDF by Word, in memory, as base64. */
export function exportPdfBase64(): Promise<string> {
  return new Promise((resolve, reject) => {
    Office.context.document.getFileAsync(Office.FileType.Pdf, { sliceSize: SLICE }, (res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) {
        reject(new BridgeError("HOST_ERROR", `Word could not export a PDF: ${res.error.message}`));
        return;
      }
      const file = res.value;
      let binary = "";
      const next = (i: number) => {
        if (i >= file.sliceCount) {
          file.closeAsync();
          resolve(btoa(binary));
          return;
        }
        file.getSliceAsync(i, (slice) => {
          if (slice.status !== Office.AsyncResultStatus.Succeeded) {
            file.closeAsync();
            reject(new BridgeError("HOST_ERROR", `PDF export failed at slice ${i}: ${slice.error.message}`));
            return;
          }
          binary += bytesToBinary(slice.value.data as number[]);
          next(i + 1);
        });
      };
      next(0);
    });
  });
}

/** Bytes → latin1 string; encoded to base64 once at the end (slice sizes aren't multiples of 3). */
function bytesToBinary(bytes: ArrayLike<number>): string {
  let bin = "";
  const CHUNK = 0x8000;
  for (let i = 0; i < bytes.length; i += CHUNK) {
    bin += String.fromCharCode(...(Array.prototype.slice.call(bytes, i, i + CHUNK) as number[]));
  }
  return bin;
}

export async function pageCount(ctx: Word.RequestContext): Promise<number> {
  const pages = ctx.document.activeWindow.activePane.pages;
  pages.load("items");
  await ctx.sync();
  return pages.items.length;
}
