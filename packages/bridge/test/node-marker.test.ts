import { execFileSync } from "node:child_process";
import { chmodSync, mkdtempSync, readdirSync, readFileSync, statSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { blankPackage, markPackage } from "../src/autoopen/marker.js";
import { NodeAutoOpenMarker } from "../src/autoopen/node-marker.js";

const OPTS = { addinId: "823df7f1-57bb-43f6-a499-0c88ad80c614", version: "0.1.0" };

async function codeOf(p: Promise<unknown>): Promise<string | undefined> {
  try {
    await p;
    return undefined;
  } catch (e) {
    return (e as { code?: string }).code;
  }
}

function tempDoc(bytes: Uint8Array, mode = 0o644): { dir: string; path: string } {
  const dir = mkdtempSync(join(tmpdir(), "office-bridge-marker-"));
  const path = join(dir, "Informe.docx");
  writeFileSync(path, bytes);
  chmodSync(path, mode);
  return { dir, path };
}

const leftovers = (dir: string) => readdirSync(dir).filter((n) => n !== "Informe.docx");

describe("NodeAutoOpenMarker", () => {
  const marker = new NodeAutoOpenMarker(OPTS);

  it("writes the marker and keeps the file mode", async () => {
    const { dir, path } = tempDoc(blankPackage(), 0o640);
    await expect(marker.markFile(path)).resolves.toBe("marked");
    expect(statSync(path).mode & 0o777).toBe(0o640);
    expect(markPackage(readFileSync(path), OPTS).changed).toBe(false);
    expect(leftovers(dir)).toEqual([]);
  });

  it("doesn't rewrite an already marked file", async () => {
    const { path } = tempDoc(markPackage(blankPackage(), OPTS).bytes);
    const before = statSync(path).mtimeMs;
    await expect(marker.markFile(path)).resolves.toBe("already_marked");
    expect(statSync(path).mtimeMs).toBe(before);
  });

  it("leaves an invalid file untouched and throws INVALID_OP", async () => {
    const junk = new TextEncoder().encode("not a zip");
    const { dir, path } = tempDoc(junk);
    expect(await codeOf(marker.markFile(path))).toBe("INVALID_OP");
    expect(new Uint8Array(readFileSync(path))).toEqual(junk);
    expect(leftovers(dir)).toEqual([]);
  });

  it("reports unwritable when the folder can't be written", async () => {
    const original = blankPackage();
    const { dir, path } = tempDoc(original);
    chmodSync(dir, 0o555);
    try {
      await expect(marker.markFile(path)).resolves.toBe("unwritable");
      expect(new Uint8Array(readFileSync(path))).toEqual(original);
      expect(leftovers(dir)).toEqual([]);
    } finally {
      chmodSync(dir, 0o755);
    }
  });

  it("reports unwritable for a read-only file in a writable folder, and leaves it alone", async () => {
    const original = blankPackage();
    const { dir, path } = tempDoc(original, 0o444);
    await expect(marker.markFile(path)).resolves.toBe("unwritable");
    expect(new Uint8Array(readFileSync(path))).toEqual(original);
    expect(statSync(path).mode & 0o777).toBe(0o444);
    expect(leftovers(dir)).toEqual([]);
  });

  it.skipIf(process.platform !== "darwin")("keeps the file's extended attributes, such as the download quarantine", async () => {
    const { path } = tempDoc(blankPackage());
    const quarantine = "0081;00000000;Safari;";
    execFileSync("xattr", ["-w", "com.apple.quarantine", quarantine, path]);
    await expect(marker.markFile(path)).resolves.toBe("marked");
    expect(execFileSync("xattr", ["-p", "com.apple.quarantine", path], { encoding: "utf8" }).trim()).toBe(quarantine);
  });

  it("throws INVALID_OP for a missing file", async () => {
    expect(await codeOf(marker.markFile(join(tmpdir(), "office-bridge-nope", "x.docx")))).toBe("INVALID_OP");
  });

  it("marks bytes in memory, and returns undefined for bytes that aren't a .docx", () => {
    const marked = marker.markBase64(Buffer.from(blankPackage()).toString("base64"));
    expect(Object.keys(unzipSync(Buffer.from(marked!, "base64")))).toContain("word/webextensions/webextension1.xml");
    expect(marker.markBase64(Buffer.from("not a zip").toString("base64"))).toBeUndefined();
  });

  it("gives a marked blank document", () => {
    const blank = unzipSync(Buffer.from(marker.blankBase64(), "base64"));
    expect(Object.keys(blank)).toContain("word/document.xml");
    expect(Object.keys(blank)).toContain("word/webextensions/webextension1.xml");
  });

  it("without an add-in id: markFile throws INVALID_OP, markBase64 is undefined, blankBase64 is an unmarked blank", async () => {
    const unset = new NodeAutoOpenMarker({ addinId: "", version: "0.1.0" });
    const { path } = tempDoc(blankPackage());
    expect(await codeOf(unset.markFile(path))).toBe("INVALID_OP");
    expect(unset.markBase64(Buffer.from(blankPackage()).toString("base64"))).toBeUndefined();
    const blank = unzipSync(Buffer.from(unset.blankBase64(), "base64"));
    expect(Object.keys(blank).some((k) => k.includes("webextension"))).toBe(false);
  });
});
