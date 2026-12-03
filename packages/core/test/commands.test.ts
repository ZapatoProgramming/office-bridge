import { describe, expect, it } from "vitest";
import { createCatalog } from "../src/commands/catalog.js";
import { PartialFailure, WithImages, type CommandContext, type FileAccess, type PageRenderer } from "../src/commands/types.js";
import { BridgeError } from "../src/kernel/errors.js";
import { DocumentRegistry } from "../src/kernel/registry.js";
import { FakeHost, FakeMarker, FakeWord, hello, type CallLog } from "./fakes.js";

class FakeFiles implements FileAccess {
  reads: string[] = [];
  writes: Array<{ path: string; b64: string; overwrite: boolean }> = [];
  async readBase64(path: string) {
    this.reads.push(path);
    return "QUJD";
  }
  existing = new Set<string>();
  async writeBase64(path: string, b64: string, opts: { overwrite: boolean }) {
    this.writes.push({ path, b64, overwrite: opts.overwrite });
  }
  async exists(path: string) {
    return this.existing.has(path);
  }
}

class FakeRenderer implements PageRenderer {
  calls: Array<{ first: number; last: number; widthPx: number }> = [];
  async render(_pdf: string, opts: { first: number; last: number; widthPx: number }) {
    this.calls.push(opts);
    const total = 3;
    const images: string[] = [];
    for (let p = opts.first; p <= Math.min(opts.last, total); p++) images.push(`PNG${p}`);
    return { pages: total, images };
  }
}

function setup(opts: { allowScripts?: boolean; newDocTimeoutMs?: number } = {}) {
  const registry = new DocumentRegistry();
  const host = new FakeHost();
  const entry = registry.attach(hello(), host);
  const files = new FakeFiles();
  const calls: CallLog = [];
  const marker = new FakeMarker(calls);
  const word = new FakeWord(calls);
  const renderer = new FakeRenderer();
  const logs: Array<{ event: string; data?: unknown }> = [];
  const ctx: CommandContext = {
    registry,
    files,
    marker,
    word,
    renderer,
    config: { allowScripts: opts.allowScripts ?? true, newDocTimeoutMs: opts.newDocTimeoutMs ?? 50 },
    log: (event, data) => logs.push({ event, data }),
  };
  const catalog = createCatalog();
  const run = async (name: string, input: unknown) => {
    const cmd = catalog.find((c) => c.name === name);
    if (!cmd) throw new Error(`no command ${name}`);
    return cmd.run(ctx, cmd.input.parse(input));
  };
  return { registry, host, entry, files, marker, word, renderer, calls, logs, run, catalog };
}

async function codeOf(p: Promise<unknown>): Promise<string | undefined> {
  try {
    await p;
    return undefined;
  } catch (e) {
    return (e as { code?: string }).code;
  }
}

describe("catalog", () => {
  it("exposes exactly the v1 tools", () => {
    const names = createCatalog()
      .map((c) => c.name)
      .sort();
    expect(names).toEqual(
      [
        "apply_edits",
        "document_info",
        "export_pdf",
        "find",
        "get_metadata",
        "list_documents",
        "list_styles",
        "new_document",
        "open_document",
        "read_document",
        "render_pages",
        "run_officejs",
        "save_document",
        "set_metadata",
        "undo_last_batch",
      ].sort(),
    );
  });
});

describe("apply_edits", () => {
  it("does not touch the document when a style doesn't exist", async () => {
    const { host, run } = setup();
    const code = await codeOf(run("apply_edits", { ops: [{ op: "update", id: "p1", style: "Missing" }] }));
    expect(code).toBe("STYLE_NOT_FOUND");
    expect(host.called("apply")).toBe(0);
  });

  it("pushes an applied batch on the undo journal and returns its id", async () => {
    const { entry, run } = setup();
    const res = (await run("apply_edits", { ops: [{ op: "delete", ids: ["p1"] }] })) as { batch_id: string };
    expect(res.batch_id).toBe("b1");
    expect(entry.journal.size).toBe(1);
  });

  it("does not push a rolled-back batch and reports a partial failure", async () => {
    const { host, entry, run } = setup();
    host.applyImpl = async () => ({
      applied: 0,
      results: [],
      record: { steps: [] },
      failed_op: 0,
      error: { code: "HOST_ERROR", message: "boom" },
      rolled_back: true,
    });
    const res = await run("apply_edits", { ops: [{ op: "delete", ids: ["p1"] }] });
    expect(res).toBeInstanceOf(PartialFailure);
    expect(entry.journal.size).toBe(0);
  });

  it("resolves image paths to base64 before calling the host", async () => {
    const { host, files, run } = setup();
    await run("apply_edits", {
      ops: [
        {
          op: "insert",
          position: "end",
          blocks: [{ type: "image", source: { path: "/img/logo.png" }, alt_text: "Logo" }],
        },
      ],
    });
    expect(files.reads).toEqual(["/img/logo.png"]);
    const sent = host.calls.find((c) => c.method === "apply")?.args as {
      ops: Array<{ blocks: Array<{ source: unknown }> }>;
    };
    expect(sent.ops[0]?.blocks[0]?.source).toEqual({ base64: "QUJD" });
  });

  it("rejects a relative image path", async () => {
    const { run } = setup();
    const code = await codeOf(
      run("apply_edits", {
        ops: [{ op: "insert", position: "end", blocks: [{ type: "image", source: { path: "logo.png" }, alt_text: "L" }] }],
      }),
    );
    expect(code).toBe("INVALID_OP");
  });
});

describe("undo_last_batch", () => {
  it("keeps the batch on the stack when the host reports STALE_BLOCK", async () => {
    const { host, entry, run } = setup();
    await run("apply_edits", { ops: [{ op: "delete", ids: ["p1"] }] });
    host.revertImpl = async () => {
      throw new BridgeError("STALE_BLOCK", "user edited p2");
    };
    expect(await codeOf(run("undo_last_batch", {}))).toBe("STALE_BLOCK");
    expect(entry.journal.size).toBe(1);
  });

  it("pops the batch after a successful revert", async () => {
    const { entry, run } = setup();
    await run("apply_edits", { ops: [{ op: "delete", ids: ["p1"] }] });
    const res = (await run("undo_last_batch", {})) as { undone: string };
    expect(res.undone).toBe("b1");
    expect(entry.journal.size).toBe(0);
  });

  it("after run_officejs, earlier batches can't be undone", async () => {
    const { run } = setup();
    await run("apply_edits", { ops: [{ op: "delete", ids: ["p1"] }] });
    await run("run_officejs", { code: "return 1;", reason: "test" });
    expect(await codeOf(run("undo_last_batch", {}))).toBe("UNDO_UNAVAILABLE");
  });
});

describe("run_officejs", () => {
  it("is refused when scripts are disabled", async () => {
    const { host, run } = setup({ allowScripts: false });
    expect(await codeOf(run("run_officejs", { code: "1", reason: "x" }))).toBe("UNSUPPORTED");
    expect(host.called("runScript")).toBe(0);
  });

  it("logs every script it runs", async () => {
    const { logs, run } = setup();
    await run("run_officejs", { code: "return 2;", reason: "needs footnotes" });
    expect(logs.find((l) => l.event === "run_officejs")?.data).toMatchObject({
      code: "return 2;",
      reason: "needs footnotes",
    });
  });
});

describe("export_pdf", () => {
  it("without a path, writes nothing and returns the page count", async () => {
    const { host, files, run } = setup();
    host.pdf = { base64: "JVBERi0=", pages: 7 } as typeof host.pdf;
    const res = (await run("export_pdf", {})) as { pages: number };
    expect(res.pages).toBe(7);
    expect(files.writes).toEqual([]);
  });

  it("rejects a relative path before exporting", async () => {
    const { host, run } = setup();
    expect(await codeOf(run("export_pdf", { path: "out.pdf" }))).toBe("INVALID_OP");
    expect(host.called("exportPdf")).toBe(0);
  });

  it("writes to an absolute path, passing overwrite through", async () => {
    const { files, run } = setup();
    await run("export_pdf", { path: "/Users/me/out.pdf", overwrite: true });
    expect(files.writes).toEqual([{ path: "/Users/me/out.pdf", b64: "JVBERi0=", overwrite: true }]);
  });
});

describe("new_document", () => {
  it("requires content when a base document is given", async () => {
    const { run } = setup();
    expect(await codeOf(run("new_document", { from: "/Users/me/base.docx" }))).toBe("INVALID_OP");
  });

  it("into mode refuses a document that isn't empty", async () => {
    const { host, run } = setup();
    host.infoValue = { ...host.infoValue, empty: false };
    expect(
      await codeOf(run("new_document", { from: "/Users/me/base.docx", content: "clear", mode: "into" })),
    ).toBe("INVALID_OP");
    expect(host.called("loadBase")).toBe(0);
  });

  it("new_window returns waiting_for_panel when the new panel doesn't connect in time", async () => {
    const { host, run } = setup();
    const res = (await run("new_document", { from: "/Users/me/base.docx", content: "outline" })) as {
      status: string;
    };
    expect(host.called("createDocument")).toBe(1);
    expect(res.status).toBe("waiting_for_panel");
  });

  it("new_window clears the base's metadata once the new document connects", async () => {
    const { registry, run } = setup();
    const newHost = new FakeHost();
    newHost.metadata = { writing_style: "inherited" };
    const pending = run("new_document", { from: "/Users/me/base.docx", content: "keep" });
    setTimeout(() => registry.attach(hello({ sessionKey: "new", title: "Document2" }), newHost), 5);
    const res = (await pending) as { doc: string; status: string };
    expect(res).toMatchObject({ doc: "doc2", status: "connected" });
    expect(newHost.metadata).toEqual({});
  });

  const createArgs = (host: FakeHost) => host.calls.find((c) => c.method === "createDocument")?.args;

  it("new_window sends the base marked in memory", async () => {
    const { registry, host, files, run } = setup();
    const pending = run("new_document", { from: "/Users/me/base.docx", content: "keep" });
    setTimeout(() => registry.attach(hello({ sessionKey: "new", title: "Document2" }), new FakeHost()), 5);
    await expect(pending).resolves.toMatchObject({ status: "connected" });
    expect(createArgs(host)).toEqual({ base64: "M:QUJD", content: "keep" });
    expect(files.writes).toEqual([]);
  });

  it("new_window blank sends the marked minimal document", async () => {
    const { host, run } = setup();
    await run("new_document", {});
    expect(createArgs(host)).toEqual({ base64: "BLANK", content: "keep" });
  });

  it("falls back to the unmarked base and the manual hint when it can't be marked", async () => {
    const { host, marker, run } = setup();
    marker.base64Result = () => undefined;
    const res = (await run("new_document", { from: "/Users/me/base.docx", content: "outline" })) as { hint: string };
    expect(createArgs(host)).toEqual({ base64: "QUJD", content: "outline" });
    expect(res.hint).toContain("Ask the user to open the Office Bridge panel");
  });

  it("a marked new window that doesn't connect in time gets the wait-then-click hint", async () => {
    const { run } = setup();
    const res = (await run("new_document", { from: "/Users/me/base.docx", content: "keep" })) as {
      status: string;
      hint: string;
    };
    expect(res.status).toBe("waiting_for_panel");
    expect(res.hint).toContain("hasn't connected yet");
  });
});

describe("open_document", () => {
  const PATH = "/Users/me/Informe.docx";
  const effects = (calls: CallLog) => calls.filter((c) => /^(close|markFile|open) /.test(c));

  it("returns the connected document when Word already has it with the panel", async () => {
    const { registry, word, calls, run } = setup();
    registry.attach(hello({ sessionKey: "tmp", url: "/tmp/x.docx", title: "x.docx" }), new FakeHost());
    word.aliases = { "/tmp/x.docx": "/private/tmp/x.docx" };
    const res = await run("open_document", { path: "/private/tmp/x.docx" });
    expect(res).toEqual({ doc: "doc2", status: "already_connected" });
    expect(effects(calls)).toEqual([]);
  });

  it("refuses to reopen a document with unsaved changes", async () => {
    const { word, calls, run } = setup();
    word.state = "unsaved";
    const res = await run("open_document", { path: PATH });
    expect(res).toBeInstanceOf(PartialFailure);
    expect((res as PartialFailure).payload).toMatchObject({ status: "needs_user", reason: "unsaved_changes" });
    expect(effects(calls)).toEqual([]);
  });

  it("asks the user when Word can't be asked and the file looks open", async () => {
    const { word, calls, run } = setup();
    word.state = "unknown";
    const res = await run("open_document", { path: PATH });
    expect((res as PartialFailure).payload).toMatchObject({ status: "needs_user", reason: "cannot_check" });
    expect(effects(calls)).toEqual([]);
  });

  it("closes a saved open document, marks it and opens it again", async () => {
    const { registry, word, calls, run } = setup();
    word.state = "saved";
    word.onOpen = () => registry.attach(hello({ sessionKey: "reopened", url: PATH }), new FakeHost());
    const res = await run("open_document", { path: PATH });
    expect(res).toMatchObject({ status: "connected" });
    expect(effects(calls)).toEqual([`close ${PATH}`, `markFile ${PATH}`, `open ${PATH}`]);
  });

  it("reopens a document it closed when the marker can't be written into it", async () => {
    const { word, marker, calls, run } = setup();
    word.state = "saved";
    marker.fileError = new BridgeError("INVALID_OP", "The file isn't a Word document (.docx).");
    expect(await codeOf(run("open_document", { path: PATH }))).toBe("INVALID_OP");
    expect(effects(calls)).toEqual([`close ${PATH}`, `markFile ${PATH}`, `open ${PATH}`]);
  });

  it("doesn't open a document it didn't close when the marker fails", async () => {
    const { marker, calls, run } = setup();
    marker.fileError = new BridgeError("INVALID_OP", "The file isn't a Word document (.docx).");
    expect(await codeOf(run("open_document", { path: PATH }))).toBe("INVALID_OP");
    expect(effects(calls)).toEqual([`markFile ${PATH}`]);
  });

  it("marks, opens and returns the document whose panel connects", async () => {
    const { registry, word, run } = setup();
    word.onOpen = () => {
      registry.attach(hello({ sessionKey: "other", url: "/Users/me/Otro.docx" }), new FakeHost());
      registry.attach(hello({ sessionKey: "wanted", url: PATH }), new FakeHost());
    };
    const res = await run("open_document", { path: PATH });
    expect(res).toEqual({ doc: "doc3", status: "connected", marked: true });
  });

  it("returns waiting_for_panel when the panel doesn't connect in time", async () => {
    const { run } = setup();
    const res = await run("open_document", { path: PATH });
    expect(res).toMatchObject({ status: "waiting_for_panel", marked: true });
    expect((res as { hint: string }).hint).toContain("list_documents");
  });

  it("opens without marker and asks for the click when the file can't be written", async () => {
    const { marker, calls, run } = setup({ newDocTimeoutMs: 2000 });
    marker.fileResult = "unwritable";
    const started = Date.now();
    const res = await run("open_document", { path: PATH });
    expect(Date.now() - started).toBeLessThan(1000);
    expect(effects(calls)).toEqual([`markFile ${PATH}`, `open ${PATH}`]);
    expect(res).toMatchObject({ status: "waiting_for_panel", marked: false });
    expect((res as { hint: string }).hint).toContain("Home → Office Bridge");
  });

  it("rejects network and device paths before touching anything", async () => {
    const { calls, run } = setup();
    for (const path of ["\\\\host\\share\\x.docx", "//host/share/x.docx", "\\\\?\\C:\\a\\x.docx", "\\\\.\\C:\\a\\x.docx"]) {
      expect(await codeOf(run("open_document", { path }))).toBe("INVALID_OP");
    }
    expect(calls).toEqual([]);
  });

  it("rejects a local path that resolves to a network share", async () => {
    const { word, calls, run } = setup();
    word.aliases = { "C:\\a\\link.docx": "\\\\host\\share\\x.docx" };
    expect(await codeOf(run("open_document", { path: "C:\\a\\link.docx" }))).toBe("INVALID_OP");
    expect(calls).toEqual([]);
  });

  it("accepts .DOCX and .docm and rejects other files before touching anything", async () => {
    const { registry, word, calls, run } = setup();
    word.onOpen = () => registry.attach(hello({ sessionKey: "up", url: "/a/INFORME.DOCX" }), new FakeHost());
    await expect(run("open_document", { path: "/a/INFORME.DOCX" })).resolves.toMatchObject({ status: "connected" });
    calls.length = 0;
    expect(await codeOf(run("open_document", { path: "/a/x.doc" }))).toBe("INVALID_OP");
    expect(await codeOf(run("open_document", { path: "/a/x.pdf" }))).toBe("INVALID_OP");
    expect(await codeOf(run("open_document", { path: "a/x.docx" }))).toBe("INVALID_OP");
    expect(calls).toEqual([]);
    await expect(run("open_document", { path: "/a/macros.docm" })).resolves.toMatchObject({
      status: "waiting_for_panel",
    });
  });
});

describe("list_documents and document_info", () => {
  it("flag cloud documents", async () => {
    const { registry, run } = setup();
    registry.attach(
      hello({ sessionKey: "c", url: "https://contoso-my.sharepoint.com/x.docx", title: "x.docx" }),
      new FakeHost(),
    );
    const res = (await run("list_documents", {})) as { documents: Array<{ id: string; cloud: boolean }> };
    expect(res.documents.map((d) => d.cloud)).toEqual([false, true]);
  });
});

const pdfOf = (pages: number) => Buffer.from(`%PDF-1.7 ${"<< /Type /Page >> ".repeat(pages)}/Type /Pages`).toString("base64");

describe("export_pdf checks the PDF is this document's", () => {
  it("retries once when the PDF's page count isn't the document's", async () => {
    const { host, files, run } = setup();
    host.pdfQueue = [
      { base64: pdfOf(5), pages: 2 },
      { base64: pdfOf(2), pages: 2 },
    ];
    const res = (await run("export_pdf", { path: "/Users/me/a.pdf" })) as { pages: number };
    expect(res.pages).toBe(2);
    expect(host.called("exportPdf")).toBe(2);
    expect(files.writes).toHaveLength(1);
  });

  it("refuses to write a PDF that keeps coming out with another document's pages", async () => {
    const { host, files, run } = setup();
    host.pdf = { base64: pdfOf(5), pages: 2 };
    expect(await codeOf(run("export_pdf", { path: "/Users/me/a.pdf" }))).toBe("HOST_ERROR");
    expect(files.writes).toEqual([]);
  });

  it("runs exports of different documents one at a time", async () => {
    const { registry, run } = setup();
    const order: string[] = [];
    const slow = (name: string) => {
      const h = new FakeHost();
      h.exportPdf = async () => {
        order.push(`${name}:start`);
        await new Promise((r) => setTimeout(r, 20));
        order.push(`${name}:end`);
        return { base64: pdfOf(1), pages: 1 };
      };
      return registry.attach(hello({ sessionKey: name, url: `/Users/test/${name}.docx`, title: `${name}.docx` }), h);
    };
    const a = slow("a");
    const b = slow("b");
    await Promise.all([run("export_pdf", { doc: a.id }), run("export_pdf", { doc: b.id })]);
    expect(order).toEqual(["a:start", "a:end", "b:start", "b:end"]);
  });
});

describe("render_pages", () => {
  it("returns the pages as PNG images", async () => {
    const { host, renderer, run } = setup();
    host.pdf = { base64: pdfOf(3), pages: 3 };
    const res = (await run("render_pages", { from: 2 })) as WithImages;
    expect(res).toBeInstanceOf(WithImages);
    expect(res.payload).toMatchObject({ pages: 3, shown: [2, 3] });
    expect(res.images.map((i) => i.base64)).toEqual(["PNG2", "PNG3"]);
    expect(renderer.calls[0]).toMatchObject({ first: 2, last: 9, widthPx: 900 });
  });

  it("refuses more than 8 pages at once and pages past the end", async () => {
    const { host, run } = setup();
    host.pdf = { base64: pdfOf(3), pages: 3 };
    expect(await codeOf(run("render_pages", { from: 1, to: 20 }))).toBe("INVALID_OP");
    expect(await codeOf(run("render_pages", { from: 5 }))).toBe("INVALID_OP");
  });
});

describe("find", () => {
  const para = (id: string, text: string) => ({ id, type: "paragraph" as const, style: "Normal", text });

  it("finds literal text in paragraphs and table cells, with ids and cells, without marking them read", async () => {
    const { host, run } = setup();
    host.readPages = [
      {
        container: "body",
        detail: "text",
        blocks: [
          para("p1", "Ver la Tabla 3 y la tabla 4."),
          { id: "t1", type: "table", style: "Table Grid", header_rows: 1, rows: [[{ text: "Nombre" }, { text: "Tabla 9" }]] },
        ],
      },
    ];
    const res = (await run("find", { pattern: "tabla" })) as { count: number; matches: Array<Record<string, unknown>> };
    expect(res.count).toBe(3);
    expect(res.matches.map((m) => [m.id, m.row, m.col, m.match])).toEqual([
      ["p1", undefined, undefined, "Tabla"],
      ["p1", undefined, undefined, "tabla"],
      ["t1", 0, 1, "Tabla"],
    ]);
    expect(host.calls.find((c) => c.method === "read")!.args).toMatchObject({ mark_seen: false, detail: "text" });
  });

  it("takes regular expressions, case and whole words, and pages through the document", async () => {
    const { host, run } = setup();
    host.readPages = [
      { container: "body", detail: "text", blocks: [para("p1", "Figura 1, Figura 12")], next: "p2" },
      { container: "body", detail: "text", blocks: [para("p2", "figura 2; Configuración")] },
    ];
    const res = (await run("find", { pattern: "Figura \\d+", regex: true, match_case: true })) as { count: number };
    expect(res.count).toBe(2);
    expect(host.called("read")).toBe(2);
    expect((host.calls.filter((c) => c.method === "read")[1]!.args as { from: string }).from).toBe("p2");

    host.calls = [];
    host.readPages = [{ container: "body", detail: "text", blocks: [para("p2", "figura 2; Configuración")] }];
    const whole = (await run("find", { pattern: "figura", whole_word: true })) as { count: number };
    expect(whole.count).toBe(1);
  });

  it("reports an invalid regular expression", async () => {
    const { run } = setup();
    expect(await codeOf(run("find", { pattern: "(", regex: true }))).toBe("INVALID_OP");
  });
});

describe("save_document", () => {
  it("passes a suggested name to Word's dialog", async () => {
    const { host, run } = setup();
    await run("save_document", { name: "Informe final.docx" });
    expect(host.calls.find((c) => c.method === "save")!.args).toEqual({ name: "Informe final" });
  });

  it("saves as another file, refusing to replace one without overwrite", async () => {
    const { host, files, calls, entry, run } = setup();
    files.existing.add("/Users/me/Copia.docx");
    expect(await codeOf(run("save_document", { path: "/Users/me/Copia.docx" }))).toBe("INVALID_OP");
    host.infoValue = { ...host.infoValue, url: "/Users/me/Copia.docx", title: "Copia.docx" };
    await run("save_document", { path: "/Users/me/Copia.docx", overwrite: true });
    expect(calls).toContain("saveAs /Users/test/doc.docx -> /Users/me/Copia.docx");
    expect(entry.hello.url).toBe("/Users/me/Copia.docx");
  });

  it("refuses relative and non-.docx paths", async () => {
    const { run } = setup();
    expect(await codeOf(run("save_document", { path: "Copia.docx" }))).toBe("INVALID_OP");
    expect(await codeOf(run("save_document", { path: "/Users/me/Copia.pdf" }))).toBe("INVALID_OP");
  });

  it("saving to the document's own path is a plain save", async () => {
    const { host, calls, run } = setup();
    await run("save_document", { path: "/Users/test/doc.docx" });
    expect(host.called("save")).toBe(1);
    expect(calls.some((c) => c.startsWith("saveAs"))).toBe(false);
  });
});
