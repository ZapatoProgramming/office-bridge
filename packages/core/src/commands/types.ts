import type { z } from "zod";
import { BridgeError } from "../kernel/errors.js";
import type { DocumentRegistry } from "../kernel/registry.js";

/** Local file access, implemented by the daemon. Paths are always absolute. */
export interface FileAccess {
  readBase64(absPath: string): Promise<string>;
  exists(absPath: string): Promise<boolean>;
  writeBase64(absPath: string, b64: string, opts: { overwrite: boolean }): Promise<void>;
}

export type MarkFileResult = "marked" | "already_marked" | "unwritable";

/** The auto-open marker (design §5.1). The daemon implements it: it knows the add-in id and version. */
export interface AutoOpenMarker {
  /** Writes the marker into the file. Throws INVALID_OP when the file can't be read or isn't a .docx package. */
  markFile(absPath: string): Promise<MarkFileResult>;
  /** The same marker on bytes in memory; undefined when they aren't a .docx package. */
  markBase64(b64: string): string | undefined;
  /** A minimal blank .docx, marked when the add-in id is known. */
  blankBase64(): string;
}

export type OpenState = "closed" | "saved" | "unsaved" | "unknown";

/** Word on this computer, implemented by the daemon. Paths are absolute. */
export interface WordApp {
  /** realpath (falls back to the input) in Unicode NFC; equal strings mean the same file. */
  canonical(absPath: string): Promise<string>;
  /** "unknown": Word couldn't be asked and the file looks open (lock file). */
  openState(absPath: string): Promise<OpenState>;
  /** Closes it only if Word reports it saved; throws otherwise. */
  close(absPath: string): Promise<void>;
  open(absPath: string): Promise<void>;
  /**
   * Save As: Word saves the open document (found by its current path, or by its window name when it
   * was never saved) to `dest` and keeps editing that file. Throws UNSUPPORTED where it can't.
   */
  saveAs(doc: { path: string; name: string }, dest: string): Promise<void>;
}

/** Turns PDF pages into PNG images, implemented by the daemon (macOS: PDFKit). */
export interface PageRenderer {
  /** 1-based, inclusive page range; returns one PNG (base64) per page that exists. */
  render(pdfBase64: string, opts: { first: number; last: number; widthPx: number }): Promise<{ pages: number; images: string[] }>;
}

export interface CommandConfig {
  allowScripts: boolean;
  newDocTimeoutMs: number;
}

export interface CommandContext {
  registry: DocumentRegistry;
  files: FileAccess;
  marker: AutoOpenMarker;
  word: WordApp;
  renderer: PageRenderer;
  config: CommandConfig;
  log(event: string, data?: Record<string, unknown>): void;
}

export interface Command<S extends z.ZodObject = z.ZodObject> {
  name: string;
  description: string;
  input: S;
  run(ctx: CommandContext, input: z.infer<S>): Promise<unknown>;
}

export type AnyCommand = Command<any>;

export function defineCommand<S extends z.ZodObject>(c: Command<S>): Command<S> {
  return c;
}

/** A result that carries useful data but means the request didn't fully succeed (MCP: isError). */
export class PartialFailure {
  constructor(readonly payload: Record<string, unknown>) {}
}

/** A result with images (PNG, base64) after its JSON payload (MCP: image content). */
export class WithImages {
  constructor(
    readonly payload: Record<string, unknown>,
    readonly images: Array<{ base64: string; mimeType: string }>,
  ) {}
}

export function isAbsolutePath(p: string): boolean {
  return p.startsWith("/") || /^[A-Za-z]:[\\/]/.test(p) || p.startsWith("\\\\");
}

export function requireAbsolute(p: string, what: string): void {
  if (!isAbsolutePath(p)) {
    throw new BridgeError("INVALID_OP", `${what} must be an absolute path (got "${p}").`);
  }
}

export function isCloudUrl(url: string): boolean {
  return /^https?:\/\//i.test(url);
}
