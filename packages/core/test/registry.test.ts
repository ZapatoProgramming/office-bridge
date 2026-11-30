import { describe, expect, it } from "vitest";
import { DocumentRegistry } from "../src/kernel/registry.js";
import { FakeHost, hello } from "./fakes.js";

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

function codeOf(fn: () => unknown): string | undefined {
  try {
    fn();
    return undefined;
  } catch (e) {
    return (e as { code?: string }).code;
  }
}

describe("DocumentRegistry", () => {
  it("with no documents, resolve fails with NO_DOCUMENT", () => {
    const r = new DocumentRegistry();
    expect(codeOf(() => r.resolve())).toBe("NO_DOCUMENT");
  });

  it("with one document, doc is optional", () => {
    const r = new DocumentRegistry();
    const e = r.attach(hello(), new FakeHost());
    expect(e.id).toBe("doc1");
    expect(r.resolve().id).toBe("doc1");
  });

  it("with two documents and no doc, fails with AMBIGUOUS_DOCUMENT listing candidates", () => {
    const r = new DocumentRegistry();
    r.attach(hello({ sessionKey: "a", title: "A.docx" }), new FakeHost());
    r.attach(hello({ sessionKey: "b", title: "B.docx" }), new FakeHost());
    let err: { code?: string; details?: { candidates?: Array<{ id: string; title: string }> } } = {};
    try {
      r.resolve();
    } catch (e) {
      err = e as typeof err;
    }
    expect(err.code).toBe("AMBIGUOUS_DOCUMENT");
    expect(err.details?.candidates).toEqual([
      { id: "doc1", title: "A.docx" },
      { id: "doc2", title: "B.docx" },
    ]);
    expect(r.resolve("doc2").hello.title).toBe("B.docx");
  });

  it("an unknown doc id fails with DOCUMENT_GONE", () => {
    const r = new DocumentRegistry();
    r.attach(hello(), new FakeHost());
    expect(codeOf(() => r.resolve("doc9"))).toBe("DOCUMENT_GONE");
  });

  it("a reconnect with the same sessionKey keeps the id and the undo stack", () => {
    const r = new DocumentRegistry();
    const first = r.attach(hello({ sessionKey: "k" }), new FakeHost());
    first.journal.push("b1", { steps: [] });
    r.detach("k", 1000);
    expect(codeOf(() => r.resolve("doc1"))).toBe("DOCUMENT_GONE");

    const host2 = new FakeHost();
    const again = r.attach(hello({ sessionKey: "k" }), host2);
    expect(again.id).toBe("doc1");
    expect(again.host).toBe(host2);
    expect(again.journal.size).toBe(1);
  });

  it("ignores a late close from a socket that was already replaced by a reconnect", () => {
    const r = new DocumentRegistry();
    const oldHost = new FakeHost();
    r.attach(hello({ sessionKey: "k" }), oldHost);
    r.attach(hello({ sessionKey: "k" }), new FakeHost());
    r.detach("k", 1000, oldHost);
    expect(r.resolve("doc1").connected).toBe(true);
  });

  it("forgets a document after the grace period", async () => {
    const r = new DocumentRegistry();
    r.attach(hello({ sessionKey: "k" }), new FakeHost());
    r.detach("k", 10);
    await sleep(40);
    const again = r.attach(hello({ sessionKey: "k" }), new FakeHost());
    expect(again.id).toBe("doc2");
    expect(again.journal.size).toBe(0);
  });

  it("enqueue runs tasks for one document one after another, in arrival order", async () => {
    const r = new DocumentRegistry();
    const e = r.attach(hello(), new FakeHost());
    const order: string[] = [];
    const slow = r.enqueue(e, async () => {
      order.push("a:start");
      await sleep(20);
      order.push("a:end");
    });
    const fast = r.enqueue(e, async () => {
      order.push("b:start");
      order.push("b:end");
    });
    await Promise.all([slow, fast]);
    expect(order).toEqual(["a:start", "a:end", "b:start", "b:end"]);
  });

  it("a failing task does not block the next one", async () => {
    const r = new DocumentRegistry();
    const e = r.attach(hello(), new FakeHost());
    const failing = r.enqueue(e, async () => {
      throw new Error("boom");
    });
    await expect(failing).rejects.toThrow("boom");
    await expect(r.enqueue(e, async () => "ok")).resolves.toBe("ok");
  });

  it("waitForNew resolves with the next new document", async () => {
    const r = new DocumentRegistry();
    r.attach(hello({ sessionKey: "a" }), new FakeHost());
    const known = new Set(r.list().map((d) => d.id));
    const waiting = r.waitForNew(known, 1000);
    r.attach(hello({ sessionKey: "b", title: "New" }), new FakeHost());
    await expect(waiting).resolves.toMatchObject({ id: "doc2" });
  });

  it("waitForNew resolves undefined on timeout", async () => {
    const r = new DocumentRegistry();
    await expect(r.waitForNew(new Set(), 10)).resolves.toBeUndefined();
  });

  it("waitFor resolves with the first attached document that matches, ignoring others", async () => {
    const r = new DocumentRegistry();
    const waiting = r.waitFor(async (e) => e.hello.url === "/wanted.docx", 1000);
    r.attach(hello({ sessionKey: "a", url: "/other.docx" }), new FakeHost());
    r.attach(hello({ sessionKey: "b", url: "/wanted.docx" }), new FakeHost());
    await expect(waiting).resolves.toMatchObject({ id: "doc2" });
  });

  it("waitFor resolves undefined on timeout", async () => {
    const r = new DocumentRegistry();
    const waiting = r.waitFor(() => false, 10);
    r.attach(hello({ sessionKey: "a" }), new FakeHost());
    await expect(waiting).resolves.toBeUndefined();
  });

  it("numbers batches per document", () => {
    const r = new DocumentRegistry();
    const e = r.attach(hello(), new FakeHost());
    expect(e.nextBatch()).toBe("b1");
    expect(e.nextBatch()).toBe("b2");
  });
});
