import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { NodeFileAccess } from "../src/files.js";

async function codeOf(p: Promise<unknown>): Promise<string | undefined> {
  try {
    await p;
    return undefined;
  } catch (e) {
    return (e as { code?: string }).code;
  }
}

describe("NodeFileAccess", () => {
  const dir = mkdtempSync(join(tmpdir(), "office-bridge-files-"));
  const files = new NodeFileAccess();

  it("reads a file as base64", async () => {
    const p = join(dir, "a.bin");
    writeFileSync(p, Buffer.from("ABC"));
    await expect(files.readBase64(p)).resolves.toBe("QUJD");
  });

  it("rejects relative paths", async () => {
    expect(await codeOf(files.readBase64("a.bin"))).toBe("INVALID_OP");
    expect(await codeOf(files.writeBase64("out.pdf", "QUJD", { overwrite: false }))).toBe("INVALID_OP");
  });

  it("reports a missing file as INVALID_OP", async () => {
    expect(await codeOf(files.readBase64(join(dir, "missing.docx")))).toBe("INVALID_OP");
  });

  it("does not overwrite an existing file unless asked", async () => {
    const p = join(dir, "out.pdf");
    writeFileSync(p, "old");
    expect(await codeOf(files.writeBase64(p, "QUJD", { overwrite: false }))).toBe("INVALID_OP");
    expect(readFileSync(p, "utf8")).toBe("old");
    await files.writeBase64(p, "QUJD", { overwrite: true });
    expect(readFileSync(p, "utf8")).toBe("ABC");
  });
});
