import { execFileSync } from "node:child_process";
import { copyFileSync, mkdirSync, rmSync, statSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";

const WIN_KEY = "HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\Developer";

/** File name of the manifest in Word's `wef` folder on macOS. */
export const MAC_FILE = "office-bridge.xml";
export const MAC_WORD_DOCUMENTS = join(homedir(), "Library", "Containers", "com.microsoft.Word", "Data", "Documents");
const macWefDir = () => join(MAC_WORD_DOCUMENTS, "wef");

/**
 * macOS refused access to Word's folder. It protects each app's data from other apps, including
 * the terminal, unless that app has Full Disk Access. Copying the file with Finder works instead.
 */
export class SideloadBlocked extends Error {
  constructor(readonly dir: string) {
    super(`macOS blocked access to ${dir}`);
    this.name = "SideloadBlocked";
  }
}

export function isPermissionError(e: unknown): boolean {
  const code = typeof e === "object" && e !== null ? (e as { code?: unknown }).code : undefined;
  return code === "EPERM" || code === "EACCES";
}

export type SideloadState = "installed" | "missing" | "unknown";

/** Registers the manifest with Word desktop as a developer add-in. Throws SideloadBlocked on macOS. */
export function sideload(manifestPath: string, addinId: string): string {
  if (process.platform === "darwin") {
    const dir = macWefDir();
    copyManifestInto(dir, manifestPath);
    return `copied to ${join(dir, MAC_FILE)}`;
  }
  if (process.platform === "win32") {
    execFileSync("reg", ["add", WIN_KEY, "/v", addinId, "/t", "REG_SZ", "/d", manifestPath, "/f"], { stdio: "ignore" });
    return `registered in ${WIN_KEY}`;
  }
  throw new Error("Word desktop sideloading is only available on macOS and Windows.");
}

/** "blocked" means macOS kept us out of Word's folder: the user removes the file with Finder. */
export function unsideload(addinId: string): "done" | "blocked" {
  if (process.platform === "darwin") return removeManifestFrom(macWefDir());
  if (process.platform === "win32") {
    try {
      execFileSync("reg", ["delete", WIN_KEY, "/v", addinId, "/f"], { stdio: "ignore" });
    } catch {
      // not registered
    }
  }
  return "done";
}

export function sideloadState(addinId: string): SideloadState {
  if (process.platform === "darwin") return manifestState(macWefDir());
  if (process.platform === "win32") {
    try {
      execFileSync("reg", ["query", WIN_KEY, "/v", addinId], { stdio: "ignore" });
      return "installed";
    } catch {
      return "missing";
    }
  }
  return "missing";
}

// The folder operations behind the macOS path, separate so they can be tested on any folder.

export function copyManifestInto(wefDir: string, manifestPath: string): void {
  try {
    mkdirSync(wefDir, { recursive: true });
    copyFileSync(manifestPath, join(wefDir, MAC_FILE));
  } catch (e) {
    if (isPermissionError(e)) throw new SideloadBlocked(wefDir);
    throw e;
  }
}

export function manifestState(wefDir: string): SideloadState {
  try {
    statSync(join(wefDir, MAC_FILE));
    return "installed";
  } catch (e) {
    const code = (e as { code?: unknown }).code;
    return code === "ENOENT" || code === "ENOTDIR" ? "missing" : "unknown";
  }
}

export function removeManifestFrom(wefDir: string): "done" | "blocked" {
  try {
    rmSync(join(wefDir, MAC_FILE), { force: true });
    return "done";
  } catch (e) {
    if (isPermissionError(e)) return "blocked";
    throw e;
  }
}
