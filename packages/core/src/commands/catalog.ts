import { documentInfo, listDocuments, newDocument, saveDocument } from "./documents.js";
import { applyEdits, undoLastBatch } from "./edit.js";
import { exportPdf } from "./export.js";
import { getMetadata, setMetadata } from "./metadata.js";
import { listStyles, readDocument } from "./read.js";
import { runOfficeJs } from "./script.js";
import type { AnyCommand } from "./types.js";

/** Every use case, host-neutral. Interfaces (MCP today) map these 1:1. */
export function createCatalog(): AnyCommand[] {
  return [
    listDocuments,
    newDocument,
    documentInfo,
    readDocument,
    listStyles,
    applyEdits,
    undoLastBatch,
    getMetadata,
    setMetadata,
    exportPdf,
    saveDocument,
    runOfficeJs,
  ];
}
