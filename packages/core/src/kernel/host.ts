import type { ErrorPayload } from "./errors.js";
import type { Capabilities } from "./protocol.js";
import type { ContentMode, Op, ReadDocumentInput, ReadResult, StyleInfo } from "../hosts/word/model.js";

export interface DocInfo {
  title: string;
  url: string;
  /** No text, tables or images in the body. */
  empty: boolean;
  /** Word's own "no unsaved changes" flag. */
  saved: boolean;
  /** Only when the host supports page counting. */
  pages?: number;
  sections: number;
  headers_footers: Array<{ container: string; empty: boolean }>;
  metadata_keys: string[];
  /** Agent metadata was changed and the document hasn't been saved since. */
  metadata_unsaved: boolean;
}

export type ReadRequest = Omit<ReadDocumentInput, "doc" | "pages"> & {
  pages?: boolean;
  /** false: don't count this read as the agent seeing the blocks (a search, not a read). Default true. */
  mark_seen?: boolean;
};

export interface ApplyRequest {
  /** Image paths are already resolved to base64 by the daemon. */
  ops: Op[];
  follow: boolean;
  on_error: "rollback" | "stop";
}

export interface OpResult {
  created: string[];
  /** find_replace: how many matches. */
  count?: number;
  /** Paragraphs kept, emptied, so two tables don't merge into one. */
  kept_empty?: string[];
  note?: string;
}

export interface ApplyResult {
  /** One entry per applied op: ids of the blocks it created (and, for find_replace, how many matches). */
  results: OpResult[];
  /** Opaque undo record; only the same host can revert it. */
  record: unknown;
  applied: number;
  failed_op?: number;
  error?: ErrorPayload;
  rolled_back?: boolean;
  follow_skipped?: boolean;
}

export interface RevertResult {
  restored: string[];
  removed: string[];
}

/**
 * What an open document can do. Implemented by the add-in (Office.js) and, in the daemon,
 * by a remote proxy that forwards each call to the right add-in.
 */
export interface DocumentHost {
  info(): Promise<DocInfo>;
  read(req: ReadRequest): Promise<ReadResult>;
  listStyles(): Promise<StyleInfo[]>;
  apply(req: ApplyRequest): Promise<ApplyResult>;
  revert(req: { record: unknown; force: boolean }): Promise<RevertResult>;
  /**
   * Base64 PDF of the whole document; `pages` when the host can count them itself (a mismatch with the
   * PDF means Word exported another document).
   */
  exportPdf(): Promise<{ base64: string; pages?: number }>;
  getMetadata(): Promise<Record<string, string>>;
  setMetadata(key: string, value: string | null): Promise<void>;
  clearMetadata(): Promise<void>;
  /** Saves in place; `name` (no extension) only names a never-saved document. */
  save(req?: { name?: string }): Promise<void>;
  runScript(code: string): Promise<unknown>;
  /** Opens a new window from an optional base .docx. */
  createDocument(req: { base64?: string; content: ContentMode }): Promise<void>;
  /** Loads a base .docx into this (empty) document, replacing its content. */
  loadBase(req: { base64: string; content: ContentMode }): Promise<void>;
}

export type { Capabilities };
