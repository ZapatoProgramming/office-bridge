import { existsSync } from "node:fs";
import { readFile, writeFile } from "node:fs/promises";
import { isAbsolute } from "node:path";
import { BridgeError, type FileAccess } from "@office-bridge/core";

/** The only place Office Bridge touches the user's files: reading a base/image, writing a requested PDF. */
export class NodeFileAccess implements FileAccess {
  async readBase64(absPath: string): Promise<string> {
    requireAbsolute(absPath);
    try {
      return (await readFile(absPath)).toString("base64");
    } catch (e) {
      throw new BridgeError("INVALID_OP", `Can't read ${absPath}: ${(e as NodeJS.ErrnoException).code ?? String(e)}.`);
    }
  }

  async exists(absPath: string): Promise<boolean> {
    requireAbsolute(absPath);
    return existsSync(absPath);
  }

  async writeBase64(absPath: string, b64: string, opts: { overwrite: boolean }): Promise<void> {
    requireAbsolute(absPath);
    if (!opts.overwrite && existsSync(absPath)) {
      throw new BridgeError("INVALID_OP", `${absPath} already exists.`, {
        hint: "Ask the user before replacing it, then pass overwrite: true.",
      });
    }
    try {
      await writeFile(absPath, Buffer.from(b64, "base64"));
    } catch (e) {
      throw new BridgeError("INVALID_OP", `Can't write ${absPath}: ${(e as NodeJS.ErrnoException).code ?? String(e)}.`);
    }
  }
}

function requireAbsolute(p: string): void {
  if (!isAbsolute(p)) throw new BridgeError("INVALID_OP", `Path must be absolute (got "${p}").`);
}
