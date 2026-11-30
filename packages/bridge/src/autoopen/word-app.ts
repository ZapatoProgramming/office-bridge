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
  };
}
