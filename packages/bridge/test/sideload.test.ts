import { chmodSync, mkdirSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  copyManifestInto,
  isPermissionError,
  MAC_FILE,
  manifestState,
  removeManifestFrom,
  SideloadBlocked,
} from "../src/cli/sideload.js";

// A folder the user can't enter or write stands in for Word's container, which macOS protects.
// Root ignores permissions and Windows has no chmod, so these cases can't be reproduced there.
const canDenyAccess = process.platform !== "win32" && process.getuid?.() !== 0;

const locked: string[] = [];
function lock(dir: string, mode: number): void {
  chmodSync(dir, mode);
  locked.push(dir);
}
afterEach(() => {
  for (const dir of locked.splice(0)) chmodSync(dir, 0o700);
});

function fixture(): { root: string; manifest: string } {
  const root = mkdtempSync(join(tmpdir(), "office-bridge-sideload-"));
  const manifest = join(root, "source.xml");
  writeFileSync(manifest, "<OfficeApp/>");
  return { root, manifest };
}

describe("isPermissionError", () => {
  it("recognizes EPERM and EACCES only", () => {
    expect(isPermissionError(Object.assign(new Error("x"), { code: "EPERM" }))).toBe(true);
    expect(isPermissionError(Object.assign(new Error("x"), { code: "EACCES" }))).toBe(true);
    expect(isPermissionError(Object.assign(new Error("x"), { code: "ENOENT" }))).toBe(false);
    expect(isPermissionError("EPERM")).toBe(false);
    expect(isPermissionError(undefined)).toBe(false);
  });
});

describe("copyManifestInto", () => {
  it("creates the folder and copies the manifest under the name Word looks for", () => {
    const { root, manifest } = fixture();
    const wef = join(root, "Documents", "wef");
    copyManifestInto(wef, manifest);
    expect(readFileSync(join(wef, MAC_FILE), "utf8")).toBe("<OfficeApp/>");
    expect(manifestState(wef)).toBe("installed");
  });

  it.skipIf(!canDenyAccess)("throws SideloadBlocked naming the folder when access is denied", () => {
    const { root, manifest } = fixture();
    const documents = join(root, "Documents");
    mkdirSync(documents);
    lock(documents, 0o500);
    const wef = join(documents, "wef");
    let thrown: unknown;
    try {
      copyManifestInto(wef, manifest);
    } catch (e) {
      thrown = e;
    }
    expect(thrown).toBeInstanceOf(SideloadBlocked);
    expect((thrown as SideloadBlocked).dir).toBe(wef);
  });
});

describe("manifestState", () => {
  it("is missing when the folder or the file doesn't exist", () => {
    const { root } = fixture();
    expect(manifestState(join(root, "nowhere", "wef"))).toBe("missing");
    const wef = join(root, "wef");
    mkdirSync(wef);
    expect(manifestState(wef)).toBe("missing");
  });

  it.skipIf(!canDenyAccess)("is unknown when the folder can't be read", () => {
    const { root } = fixture();
    const documents = join(root, "Documents");
    mkdirSync(join(documents, "wef"), { recursive: true });
    lock(documents, 0o000);
    expect(manifestState(join(documents, "wef"))).toBe("unknown");
  });
});

describe("removeManifestFrom", () => {
  it("removes the manifest, and succeeds when there is none", () => {
    const { root, manifest } = fixture();
    const wef = join(root, "wef");
    copyManifestInto(wef, manifest);
    expect(removeManifestFrom(wef)).toBe("done");
    expect(manifestState(wef)).toBe("missing");
    expect(removeManifestFrom(join(root, "nowhere"))).toBe("done");
  });

  it.skipIf(!canDenyAccess)("reports blocked when the folder can't be changed", () => {
    const { root, manifest } = fixture();
    const wef = join(root, "wef");
    copyManifestInto(wef, manifest);
    lock(wef, 0o500);
    expect(removeManifestFrom(wef)).toBe("blocked");
  });
});
