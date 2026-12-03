import { describe, expect, it } from "vitest";
import { createWordApp, type Runner } from "../src/autoopen/word-app.js";

interface Call {
  cmd: string;
  args: string[];
}

/** A Runner that answers osascript by what the script does, and records every call. */
function fakeRunner(answers: { running?: string; list?: string | Error; close?: string; saveAs?: string } = {}) {
  const calls: Call[] = [];
  const run: Runner = async (cmd, args) => {
    calls.push({ cmd, args });
    const script = args.join("\n");
    if (cmd !== "osascript") return "";
    if (script.includes('application "Microsoft Word" is running')) return answers.running ?? "true";
    if (script.includes("saving no")) return answers.close ?? "closed";
    if (script.includes("save as d")) return answers.saveAs ?? "saved";
    if (script.includes("full name of d")) {
      if (answers.list instanceof Error) throw answers.list;
      return answers.list ?? "";
    }
    return "";
  };
  return { run, calls };
}

const identity = (p: string) => p;

async function codeOf(p: Promise<unknown>): Promise<string | undefined> {
  try {
    await p;
    return undefined;
  } catch (e) {
    return (e as { code?: string }).code;
  }
}

describe("createWordApp", () => {
  it("canonical resolves symlinks and normalizes to NFC", async () => {
    const word = createWordApp({
      platform: "darwin",
      run: fakeRunner().run,
      realpath: (p) => (p === "/tmp/a.docx" ? "/private/tmp/a.docx" : p),
    });
    await expect(word.canonical("/tmp/a.docx")).resolves.toBe("/private/tmp/a.docx");
    expect(await word.canonical("/x/Bita\u0301cora.docx")).toBe(await word.canonical("/x/Bit\u00e1cora.docx"));
  });

  it("canonical keeps a path that doesn't exist", async () => {
    const word = createWordApp({
      platform: "darwin",
      run: fakeRunner().run,
      realpath: () => {
        throw new Error("ENOENT");
      },
    });
    await expect(word.canonical("/nope/x.docx")).resolves.toBe("/nope/x.docx");
  });

  it("mac: doesn't send Word any AppleScript when it isn't running", async () => {
    const { run, calls } = fakeRunner({ running: "false\n" });
    const word = createWordApp({ platform: "darwin", run, realpath: identity, exists: () => false });
    await expect(word.openState("/a/x.docx")).resolves.toBe("closed");
    expect(calls).toHaveLength(1);
    expect(calls[0]!.args.join("\n")).not.toContain('tell application "Microsoft Word"');
  });

  it("mac: reports saved/unsaved from Word's window list", async () => {
    const { run } = fakeRunner({
      list: "true\tA 6.1.docx\t/Volumes/DanielDisk/U/A 6.1.docx\nfalse\tb.docx\t/private/tmp/b.docx\n",
    });
    const word = createWordApp({
      platform: "darwin",
      run,
      realpath: (p) => (p === "/tmp/b.docx" ? "/private/tmp/b.docx" : p),
      exists: () => false,
    });
    await expect(word.openState("/Volumes/DanielDisk/U/A 6.1.docx")).resolves.toBe("saved");
    await expect(word.openState("/tmp/b.docx")).resolves.toBe("unsaved");
    await expect(word.openState("/a/other.docx")).resolves.toBe("closed");
  });

  it("mac: ignores never-saved documents and blank lines", async () => {
    const { run } = fakeRunner({ list: "true\tDocumento1\t\n\n" });
    const word = createWordApp({ platform: "darwin", run, realpath: identity, exists: () => false });
    await expect(word.openState("/a/x.docx")).resolves.toBe("closed");
  });

  it("mac: a document with the same name open from elsewhere (OneDrive) is unknown, never closed", async () => {
    const { run } = fakeRunner({
      list: "true\tInforme.docx\t/https///d.docs.live.net/abc/Informe.docx\n",
    });
    const word = createWordApp({ platform: "darwin", run, realpath: identity, exists: () => false });
    await expect(word.openState("/Users/me/OneDrive/Informe.docx")).resolves.toBe("unknown");
  });

  it("mac: matches the file name in NFC whatever form Word reports it in", async () => {
    const { run } = fakeRunner({ list: "true\tBita\u0301cora.docx\t/elsewhere/Bita\u0301cora.docx\n" });
    const word = createWordApp({ platform: "darwin", run, realpath: identity, exists: () => false });
    await expect(word.openState("/a/Bit\u00e1cora.docx")).resolves.toBe("unknown");
  });

  it("mac: falls back to the lock file when osascript fails or times out", async () => {
    const { run } = fakeRunner({ list: new Error("Command failed: timeout") });
    const locked = createWordApp({
      platform: "darwin",
      run,
      realpath: identity,
      exists: (p) => p === "/a/~$forme.docx",
    });
    await expect(locked.openState("/a/Informe.docx")).resolves.toBe("unknown");
    const free = createWordApp({ platform: "darwin", run, realpath: identity, exists: () => false });
    await expect(free.openState("/a/Informe.docx")).resolves.toBe("closed");
  });

  it("mac: close passes the path Word reported and refuses an unsaved document", async () => {
    const ok = fakeRunner({ list: "true\tx.docx\t/private/tmp/x.docx\n", close: "closed\n" });
    const word = createWordApp({
      platform: "darwin",
      run: ok.run,
      realpath: (p) => (p === "/tmp/x.docx" ? "/private/tmp/x.docx" : p),
    });
    await word.close("/tmp/x.docx");
    const closeCall = ok.calls.find((c) => c.args.join("\n").includes("saving no"))!;
    expect(closeCall.args.at(-1)).toBe("/private/tmp/x.docx");

    const dirty = fakeRunner({ list: "true\tx.docx\t/a/x.docx\n", close: "unsaved\n" });
    const refusing = createWordApp({ platform: "darwin", run: dirty.run, realpath: identity });
    await expect(refusing.close("/a/x.docx")).rejects.toThrow();
  });

  it('mac: open runs open -a "Microsoft Word" with the path as one argument', async () => {
    const { run, calls } = fakeRunner();
    const word = createWordApp({ platform: "darwin", run, realpath: identity });
    await word.open("/a/Bitácora & notas.docx");
    expect(calls).toEqual([{ cmd: "open", args: ["-a", "Microsoft Word", "/a/Bitácora & notas.docx"] }]);
  });

  it("windows: open uses rundll32 url.dll,FileProtocolHandler; openState is lock-file only", async () => {
    const { run, calls } = fakeRunner();
    const word = createWordApp({
      platform: "win32",
      run,
      realpath: identity,
      exists: (p) => p.endsWith("~$forme.docx"),
    });
    await expect(word.openState("C:\\a\\Informe.docx")).resolves.toBe("unknown");
    expect(calls).toEqual([]);
    await word.open("C:\\a\\x & y.docx");
    expect(calls).toEqual([{ cmd: "rundll32", args: ["url.dll,FileProtocolHandler", "C:\\a\\x & y.docx"] }]);
  });

  it("other platforms: open throws UNSUPPORTED", async () => {
    const word = createWordApp({ platform: "linux", run: fakeRunner().run, realpath: identity });
    expect(await codeOf(word.open("/a/x.docx"))).toBe("UNSUPPORTED");
  });

  it("saveAs passes Word's own path for the document, then the destination", async () => {
    const { run, calls } = fakeRunner({ list: "true\tInforme.docx\t/Users/me/Informe.docx\n" });
    const word = createWordApp({ platform: "darwin", run, realpath: identity, exists: () => false });
    await word.saveAs({ path: "/Users/me/Informe.docx", name: "Informe.docx" }, "/Users/me/Copia.docx");
    const save = calls.find((c) => c.args.join("\n").includes("save as d"))!;
    expect(save.args.slice(-3)).toEqual(["/Users/me/Informe.docx", "Informe.docx", "/Users/me/Copia.docx"]);
  });

  it("saveAs reports a document Word doesn't have open", async () => {
    const { run } = fakeRunner({ saveAs: "missing" });
    const word = createWordApp({ platform: "darwin", run, realpath: identity, exists: () => false });
    expect(await codeOf(word.saveAs({ path: "", name: "Documento1" }, "/Users/me/x.docx"))).toBe("HOST_ERROR");
  });

  it("saveAs is unsupported outside macOS", async () => {
    const word = createWordApp({ platform: "win32", run: fakeRunner().run, realpath: identity });
    expect(await codeOf(word.saveAs({ path: "C:\\x.docx", name: "x.docx" }, "C:\\y.docx"))).toBe("UNSUPPORTED");
  });
});
