import { describe, expect, it } from "vitest";
import { createCatalog } from "../src/commands/catalog.js";
import { PartialFailure, type CommandContext, type FileAccess } from "../src/commands/types.js";
import { BridgeError } from "../src/kernel/errors.js";
import { DocumentRegistry } from "../src/kernel/registry.js";
import { FakeHost, hello } from "./fakes.js";

class FakeFiles implements FileAccess {
  reads: string[] = [];
  writes: Array<{ path: string; b64: string; overwrite: boolean }> = [];
  async readBase64(path: string) {
    this.reads.push(path);
    return "QUJD";
  }
  async writeBase64(path: string, b64: string, opts: { overwrite: boolean }) {
    this.writes.push({ path, b64, overwrite: opts.overwrite });
  }
}

function setup(opts: { allowScripts?: boolean } = {}) {
  const registry = new DocumentRegistry();
  const host = new FakeHost();
  const entry = registry.attach(hello(), host);
  const files = new FakeFiles();
  const logs: Array<{ event: string; data?: unknown }> = [];
  const ctx: CommandContext = {
    registry,
    files,
    config: { allowScripts: opts.allowScripts ?? true, newDocTimeoutMs: 50 },
    log: (event, data) => logs.push({ event, data }),
  };
  const catalog = createCatalog();
  const run = async (name: string, input: unknown) => {
    const cmd = catalog.find((c) => c.name === name);
    if (!cmd) throw new Error(`no command ${name}`);
    return cmd.run(ctx, cmd.input.parse(input));
  };
  return { registry, host, entry, files, logs, run, catalog };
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
        "get_metadata",
        "list_documents",
        "list_styles",
        "new_document",
        "read_document",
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
