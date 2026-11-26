import type { z } from "zod";
import { BridgeError } from "../kernel/errors.js";
import type { DocumentRegistry } from "../kernel/registry.js";

/** Local file access, implemented by the daemon. Paths are always absolute. */
export interface FileAccess {
  readBase64(absPath: string): Promise<string>;
  writeBase64(absPath: string, b64: string, opts: { overwrite: boolean }): Promise<void>;
}

export interface CommandConfig {
  allowScripts: boolean;
  newDocTimeoutMs: number;
}

export interface CommandContext {
  registry: DocumentRegistry;
  files: FileAccess;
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
