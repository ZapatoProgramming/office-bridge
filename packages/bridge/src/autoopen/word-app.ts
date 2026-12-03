import { execFile } from "node:child_process";
import { existsSync, realpathSync } from "node:fs";
import { posix, win32 } from "node:path";
import { promisify } from "node:util";
import { BridgeError, type OpenState, type WordApp } from "@office-bridge/core";

/** Runs a program without a shell and returns its stdout. */
export type Runner = (cmd: string, args: string[], timeoutMs: number) => Promise<string>;

const execFileAsync = promisify(execFile);
const defaultRunner: Runner = async (cmd, args, timeoutMs) =>
  (await execFileAsync(cmd, args, { timeout: timeoutMs, encoding: "utf8", windowsHide: true })).stdout;

const OSASCRIPT_TIMEOUT_MS = 10_000;
const OPEN_TIMEOUT_MS = 30_000;
/** Long enough for the user to answer Word's "grant access" prompt. */
const SAVE_AS_TIMEOUT_MS = 120_000;

/** The useful part of a failed osascript: its error line, not the command and script. */
function scriptError(e: unknown): string {
  const err = e as { stderr?: string; killed?: boolean; signal?: string; message?: string };
  if (err.killed || err.signal === "SIGTERM") return "it took too long";
  const line = (err.stderr ?? "").trim().split("\n").pop();
  return line || "it failed";
}

/** Asked outside any `tell`: telling Word would launch it, and could trigger macOS's permission prompt. */
const IS_RUNNING = 'application "Microsoft Word" is running';

/**
 * One "saved<TAB>name<TAB>posix path" line per window. Word gives HFS paths, "" for never-saved
 * documents, and possibly a URL for documents opened from OneDrive or SharePoint.
 */
const LIST = `set out to ""
tell application "Microsoft Word"
  repeat with i from 1 to (count of windows)
    set d to document of window i
    set fn to full name of d
    set p to ""
    if fn is not "" then
      try
        set p to POSIX path of fn
      on error
        set p to fn
      end try
    end if
    set out to out & ((saved of d) as string) & tab & (name of d) & tab & p & linefeed
  end repeat
end tell
return out`;

/** Closes the window whose document is argv[1], only if Word says it's saved. */
const CLOSE = `on run argv
  set target to item 1 of argv
  tell application "Microsoft Word"
    repeat with i from 1 to (count of windows)
      set d to document of window i
      set fn to full name of d
      if fn is not "" then
        if (POSIX path of fn) is target then
          if saved of d then
            close d saving no
            return "closed"
          end if
          return "unsaved"
        end if
      end if
    end repeat
  end tell
  return "missing"
end run`;

/**
 * Save As: argv[1] is the document's POSIX path as Word lists it ("" for a never-saved document,
 * then matched by argv[2], its name); argv[3] is the destination. Saves as .docx.
 */
const SAVE_AS = `on run argv
  set src to item 1 of argv
  set nm to item 2 of argv
  set dest to (POSIX file (item 3 of argv)) as string
  tell application "Microsoft Word"
    repeat with i from 1 to (count of documents)
      set d to document i
      set fn to full name of d
      set p to ""
      try
        set p to POSIX path of fn
      end try
      if (src is not "" and p is src) or (src is "" and (name of d) is nm) then
        save as d file name dest file format format document
        return "saved"
      end if
    end repeat
  end tell
  return "missing"
end run`;

const osascriptArgs = (script: string, argv: string[] = []) => [
  ...script.split("\n").flatMap((line) => ["-e", line]),
  ...argv,
];

export interface WordAppOptions {
  platform?: NodeJS.Platform;
  run?: Runner;
  exists?: (path: string) => boolean;
  realpath?: (path: string) => string;
}

/** Word on this computer: osascript on macOS, the default file handler on Windows. */
export function createWordApp(opts: WordAppOptions = {}): WordApp {
  const platform = opts.platform ?? process.platform;
  const run = opts.run ?? defaultRunner;
  const exists = opts.exists ?? existsSync;
  const realpath = opts.realpath ?? realpathSync.native;
  const paths = platform === "win32" ? win32 : posix;

  const canonical = async (absPath: string): Promise<string> => {
    let resolved = absPath;
    try {
      resolved = realpath(absPath);
    } catch {
      // A path that doesn't exist (yet) is compared as given.
    }
    return resolved.normalize("NFC");
  };

  /** Word's owner file ("~$…") sits next to an open document; its name drops up to two characters. */
  const lockState = (target: string): OpenState => {
    const dir = paths.dirname(target);
    const name = paths.basename(target);
    const candidates = [name, name.slice(1), name.slice(2)].map((n) => paths.join(dir, `~$${n}`));
    return candidates.some((c) => exists(c)) ? "unknown" : "closed";
  };

  const listOpen = async (): Promise<Array<{ saved: boolean; name: string; path: string }>> => {
    const out = await run("osascript", osascriptArgs(LIST), OSASCRIPT_TIMEOUT_MS);
    return out
      .split("\n")
      .map((line) => line.replace(/\r$/, "").split("\t"))
      .filter((cols) => cols.length >= 3)
      .map(([saved = "", name = "", ...rest]) => ({ saved: saved.trim() === "true", name, path: rest.join("\t") }));
  };

  const findOpen = async (target: string, docs?: Awaited<ReturnType<typeof listOpen>>) => {
    for (const doc of docs ?? (await listOpen())) {
      if (doc.path.startsWith("/") && (await canonical(doc.path)) === target) return doc;
    }
    return undefined;
  };

  if (platform === "darwin") {
    return {
      canonical,
      async openState(absPath) {
        const target = await canonical(absPath);
        try {
          const running = (await run("osascript", ["-e", IS_RUNNING], OSASCRIPT_TIMEOUT_MS)).trim() === "true";
          if (!running) return "closed";
          const docs = await listOpen();
          const doc = await findOpen(target, docs);
          if (doc) return doc.saved ? "saved" : "unsaved";
          // Same file name under another path or a URL: likely this file, opened from OneDrive or
          // SharePoint. It can't be checked, so it's never closed or written to.
          const name = paths.basename(target);
          return docs.some((d) => d.name.normalize("NFC") === name) ? "unknown" : "closed";
        } catch {
          return lockState(target);
        }
      },
      async close(absPath) {
        const target = await canonical(absPath);
        const doc = await findOpen(target);
        if (!doc) return;
        const out = (await run("osascript", osascriptArgs(CLOSE, [doc.path]), OSASCRIPT_TIMEOUT_MS)).trim();
        if (out === "unsaved") {
          throw new BridgeError("INVALID_OP", `${paths.basename(target)} has unsaved changes in Word; it was not closed.`);
        }
      },
      async open(absPath) {
        await run("open", ["-a", "Microsoft Word", absPath], OPEN_TIMEOUT_MS);
      },
      async saveAs(doc, dest) {
        // Word lists the path its own way (symlinks, Unicode forms): find it by canonical path.
        const src = doc.path ? ((await findOpen(await canonical(doc.path)))?.path ?? doc.path) : "";
        let out: string;
        try {
          out = (await run("osascript", osascriptArgs(SAVE_AS, [src, doc.name, dest]), SAVE_AS_TIMEOUT_MS)).trim();
        } catch (e) {
          // Word is sandboxed: for a folder it hasn't been given, macOS asks the user to grant access.
          throw new BridgeError("HOST_ERROR", `Word didn't save ${paths.basename(dest)}: ${scriptError(e)}`, {
            hint: "Word may be asking the user to grant access to that folder: ask them to look at Word, then check whether the file was saved.",
          });
        }
        if (out !== "saved") {
          throw new BridgeError("HOST_ERROR", `Word didn't find ${doc.name || doc.path} among its open documents.`);
        }
      },
    };
  }

  const unsupported = () =>
    new BridgeError("UNSUPPORTED", "Opening and closing Word documents is only available on macOS and Windows.");

  return {
    canonical,
    async openState(absPath) {
      return lockState(await canonical(absPath));
    },
    async close() {
      throw platform === "win32"
        ? new BridgeError("UNSUPPORTED", "Closing a Word document isn't available on Windows yet.")
        : unsupported();
    },
    async open(absPath) {
      if (platform !== "win32") throw unsupported();
      await run("rundll32", ["url.dll,FileProtocolHandler", absPath], OPEN_TIMEOUT_MS);
    },
    async saveAs() {
      throw new BridgeError("UNSUPPORTED", "Saving under another name is only available on macOS for now.", {
        hint: "Without path, save_document saves in place (and shows Word's dialog for a new document).",
      });
    },
  };
}
