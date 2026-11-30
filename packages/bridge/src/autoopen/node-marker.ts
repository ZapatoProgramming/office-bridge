import { execFile } from "node:child_process";
import { randomBytes } from "node:crypto";
import { constants } from "node:fs";
import { access, copyFile, readFile, rename, rm, stat, writeFile } from "node:fs/promises";
import { basename, dirname, join } from "node:path";
import { promisify } from "node:util";
import { BridgeError, type AutoOpenMarker, type MarkFileResult } from "@office-bridge/core";
import { blankPackage, DEFAULT_LIMITS, markPackage, type MarkerOptions } from "./marker.js";

const execFileAsync = promisify(execFile);

/**
 * A copy that keeps mode, ACLs and extended attributes. On macOS Node's copyFile drops every
 * extended attribute, the download quarantine included (libuv 1.52), so `cp -p` makes it there.
 * Elsewhere copyFile is Windows' CopyFileW, which keeps alternate streams (Mark of the Web).
 */
async function copyPreserving(src: string, dest: string): Promise<void> {
  if (process.platform === "darwin") await execFileAsync("/bin/cp", ["-p", src, dest]);
  else await copyFile(src, dest, constants.COPYFILE_EXCL);
}

/**
 * The auto-open marker on the user's files. The only write it does is open_document's, to the file
 * it was given, and it's atomic: a temporary file next to it, renamed over it.
 */
export class NodeAutoOpenMarker implements AutoOpenMarker {
  constructor(private readonly opts: MarkerOptions) {}

  async markFile(absPath: string): Promise<MarkFileResult> {
    if (!this.opts.addinId) {
      throw new BridgeError("INVALID_OP", "Office Bridge isn't set up on this computer (no add-in id). Run setup.");
    }
    let original: Uint8Array;
    try {
      if ((await stat(absPath)).size > DEFAULT_LIMITS.maxTotalBytes) {
        throw new BridgeError("INVALID_OP", "The file is too large to add the auto-open marker to.");
      }
      original = await readFile(absPath);
    } catch (e) {
      if (e instanceof BridgeError) throw e;
      throw new BridgeError("INVALID_OP", `Can't read ${absPath}: ${(e as NodeJS.ErrnoException).code ?? String(e)}.`);
    }
    const { bytes, changed } = markPackage(original, this.opts);
    if (!changed) return "already_marked";

    // A copy of the original carries its mode, ACLs, extended attributes (macOS quarantine) and
    // alternate streams (Windows Mark of the Web); writing into it fails like the original would.
    const temp = join(dirname(absPath), `.~ob-${basename(absPath)}.${randomBytes(4).toString("hex")}.tmp`);
    try {
      await access(absPath, constants.W_OK);
      await copyPreserving(absPath, temp);
      await writeFile(temp, bytes); // truncates the copy in place: same inode, attributes kept
      await rename(temp, absPath);
      return "marked";
    } catch {
      await rm(temp, { force: true }).catch(() => undefined);
      return "unwritable";
    }
  }

  markBase64(b64: string): string | undefined {
    if (!this.opts.addinId) return undefined;
    try {
      return Buffer.from(markPackage(Buffer.from(b64, "base64"), this.opts).bytes).toString("base64");
    } catch {
      return undefined;
    }
  }

  blankBase64(): string {
    const blank = blankPackage();
    const bytes = this.opts.addinId ? markPackage(blank, this.opts).bytes : blank;
    return Buffer.from(bytes).toString("base64");
  }
}
