import { z } from "zod";
import { BridgeError } from "../kernel/errors.js";
import type { DocEntry } from "../kernel/registry.js";
import { defineCommand, isAbsolutePath, PartialFailure, requireAbsolute, type CommandContext } from "./types.js";

const WORD_FILE = /\.(docx|docm)$/i;

const WAITING_HINT =
  "Word opened the document but its panel hasn't connected yet. Call list_documents in a moment; " +
  "if it still isn't there, ask the user to click Home → Office Bridge.";
const UNWRITABLE_HINT =
  "The document opened, but Office Bridge couldn't write the auto-open marker into the file " +
  "(it may be read-only or in a protected folder). Ask the user to click Home → Office Bridge in it, " +
  "then call list_documents.";

const fileName = (path: string) => path.split(/[\\/]/).pop() ?? path;

/**
 * Refuses UNC and device paths (\\host\share, //host/share, \\?\, \\.\): opening one connects to
 * another machine and can hand it the user's network credentials.
 */
function requireLocal(path: string): void {
  if (/^[\\/]{2}/.test(path)) {
    throw new BridgeError("INVALID_OP", "open_document opens local files only, not network or device paths.");
  }
}

async function samePath(ctx: CommandContext, url: string, target: string): Promise<boolean> {
  return isAbsolutePath(url) && (await ctx.word.canonical(url)) === target;
}

async function findConnected(ctx: CommandContext, target: string): Promise<DocEntry | undefined> {
  for (const entry of ctx.registry.list()) if (await samePath(ctx, entry.hello.url, target)) return entry;
  return undefined;
}

export const openDocument = defineCommand({
  name: "open_document",
  description:
    "Open a local .docx or .docm in Word with the Office Bridge panel connected, and return its doc id. " +
    "Writes a small auto-open marker into the file (Word keeps it when saving) so the panel opens by itself. " +
    "Use it when the user wants to work on a specific local Word file that isn't connected. It writes to that file: " +
    "don't use it for a new_document base or for a file mentioned only for reference.",
  input: z.object({ path: z.string().describe("Absolute path of a local .docx or .docm file") }),
  async run(ctx, input) {
    requireAbsolute(input.path, "path");
    requireLocal(input.path);
    if (!WORD_FILE.test(input.path)) {
      throw new BridgeError("INVALID_OP", `open_document opens Word documents (.docx or .docm), not ${fileName(input.path)}.`);
    }
    const target = await ctx.word.canonical(input.path);
    requireLocal(target); // a link on a local disk can resolve to a share
    const name = fileName(target);

    const connected = await findConnected(ctx, target);
    if (connected) return { doc: connected.id, status: "already_connected" };

    const state = await ctx.word.openState(target);
    if (state === "unsaved") {
      return new PartialFailure({
        status: "needs_user",
        reason: "unsaved_changes",
        hint:
          `${name} is open in Word with unsaved changes, so it can't be reopened with the panel. ` +
          "Ask the user to save it, or to click Home → Office Bridge in it; then call list_documents.",
      });
    }
    if (state === "unknown") {
      return new PartialFailure({
        status: "needs_user",
        reason: "cannot_check",
        hint:
          `${name} looks open in Word, and Office Bridge can't check it for unsaved changes ` +
          "(it may be open from OneDrive or SharePoint, or Word couldn't be asked). " +
          "Ask the user to click Home → Office Bridge in it, or to close it and ask you again.",
      });
    }
    const closed = state === "saved";
    if (closed) {
      await ctx.word.close(target);
      ctx.log("open_document", { path: target, step: "closed" });
    }

    let result: Awaited<ReturnType<typeof ctx.marker.markFile>>;
    try {
      result = await ctx.marker.markFile(target);
    } catch (e) {
      // Never leave the user's document closed because of us: put it back as it was.
      if (closed) await ctx.word.open(target).catch(() => undefined);
      throw e;
    }
    ctx.log("open_document", { path: target, step: result });
    if (result === "unwritable") {
      await ctx.word.open(target);
      return { status: "waiting_for_panel", marked: false, hint: UNWRITABLE_HINT };
    }
    const marked = result === "marked";

    const waiting = ctx.registry.waitFor((e) => samePath(ctx, e.hello.url, target), ctx.config.newDocTimeoutMs);
    await ctx.word.open(target);
    ctx.log("open_document", { path: target, step: "opened" });
    const entry = await waiting;
    if (!entry) return { status: "waiting_for_panel", marked, hint: WAITING_HINT };
    return { doc: entry.id, status: "connected", marked };
  },
});
