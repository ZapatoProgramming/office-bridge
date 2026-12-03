import type { Capabilities } from "@office-bridge/core";

/** What this Word installation supports, from its requirement sets. */
export function detectCapabilities(isSetSupported: (name: string, version: string) => boolean): Capabilities {
  return {
    api16: isSetSupported("WordApi", "1.6"),
    pages: isSetSupported("WordApiDesktop", "1.2"),
    pdf: isSetSupported("PdfFile", "1.1"),
    hiddenDocument: isSetSupported("WordApiHiddenDocument", "1.3"),
    insertFile: isSetSupported("WordApi", "1.5"),
    fontReset: isSetSupported("WordApiDesktop", "1.3"),
    activate: isSetSupported("WordApiDesktop", "1.4"),
  };
}
