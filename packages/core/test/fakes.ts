import type { AutoOpenMarker, MarkFileResult, OpenState, WordApp } from "../src/commands/types.js";
import type { ApplyRequest, ApplyResult, DocInfo, DocumentHost, RevertResult } from "../src/kernel/host.js";
import type { Capabilities, Hello } from "../src/kernel/protocol.js";
import type { ContentMode, ReadResult, StyleInfo } from "../src/hosts/word/model.js";

export const ALL_CAPS: Capabilities = { api16: true, pages: true, pdf: true, hiddenDocument: true, insertFile: true };

export function hello(overrides: Partial<Hello> = {}): Hello {
  return {
    protocol: 1,
    app: "word",
    addinVersion: "0.1.0",
    platform: "Mac",
    url: "/Users/test/doc.docx",
    title: "doc.docx",
    sessionKey: "s-1",
    capabilities: ALL_CAPS,
    ...overrides,
  };
}

/** A DocumentHost that records calls and answers with configurable values. */
export class FakeHost implements DocumentHost {
  calls: Array<{ method: string; args: unknown }> = [];
  styles: StyleInfo[] = [{ name: "Normal", builtIn: true, type: "paragraph" }];
  infoValue: DocInfo = {
    title: "doc.docx",
    url: "/Users/test/doc.docx",
    empty: false,
    saved: true,
    sections: 1,
    headers_footers: [],
    metadata_keys: [],
    metadata_unsaved: false,
  };
  applyImpl: (req: ApplyRequest) => Promise<ApplyResult> = async (req) => ({
    applied: req.ops.length,
    results: req.ops.map(() => ({ created: [] })),
    record: { steps: ["fake"] },
  });
  revertImpl: (record: unknown, force: boolean) => Promise<RevertResult> = async () => ({ restored: [], removed: [] });
  metadata: Record<string, string> = {};
  pdf: { base64: string; pages?: number } = { base64: "JVBERi0=" };
  /** Pages of blocks read() returns, in order (find pages through them). */
  readPages: ReadResult[] = [];

  private log(method: string, args?: unknown) {
    this.calls.push({ method, args });
  }
  called(method: string): number {
    return this.calls.filter((c) => c.method === method).length;
  }

  async info() {
    this.log("info");
    return this.infoValue;
  }
  async read(req: unknown): Promise<ReadResult> {
    this.log("read", req);
    const page = this.readPages[this.called("read") - 1];
    return page ?? { container: "body", detail: "text", blocks: [] };
  }
  async listStyles() {
    this.log("listStyles");
    return this.styles;
  }
  async apply(req: ApplyRequest) {
    this.log("apply", req);
    return this.applyImpl(req);
  }
  async revert(req: { record: unknown; force: boolean }) {
    this.log("revert", req);
    return this.revertImpl(req.record, req.force);
  }
  /** Results of successive exportPdf calls; `pdf` once these run out. */
  pdfQueue: Array<{ base64: string; pages?: number }> = [];
  async exportPdf() {
    this.log("exportPdf");
    return this.pdfQueue.shift() ?? this.pdf;
  }
  async getMetadata() {
    this.log("getMetadata");
    return { ...this.metadata };
  }
  async setMetadata(key: string, value: string | null) {
    this.log("setMetadata", { key, value });
    if (value === null) delete this.metadata[key];
    else this.metadata[key] = value;
  }
  async clearMetadata() {
    this.log("clearMetadata");
    this.metadata = {};
  }
  async save(req?: { name?: string }) {
    this.log("save", req);
  }
  async runScript(code: string) {
    this.log("runScript", code);
    return { ok: true };
  }
  async createDocument(req: { base64?: string; content: ContentMode }) {
    this.log("createDocument", req);
  }
  async loadBase(req: { base64: string; content: ContentMode }) {
    this.log("loadBase", req);
  }
}

/** Records every call of FakeMarker and FakeWord in one list, so tests can check their order. */
export type CallLog = string[];

export class FakeMarker implements AutoOpenMarker {
  fileResult: MarkFileResult = "marked";
  /** When set, markFile throws it (a file that can't be read or isn't a .docx package). */
  fileError?: Error;
  base64Result: (b64: string) => string | undefined = (b64) => `M:${b64}`;
  constructor(readonly log: CallLog = []) {}
  async markFile(absPath: string): Promise<MarkFileResult> {
    this.log.push(`markFile ${absPath}`);
    if (this.fileError) throw this.fileError;
    return this.fileResult;
  }
  markBase64(b64: string): string | undefined {
    this.log.push("markBase64");
    return this.base64Result(b64);
  }
  blankBase64(): string {
    this.log.push("blankBase64");
    return "BLANK";
  }
}

export class FakeWord implements WordApp {
  state: OpenState = "closed";
  /** canonical() maps these paths; anything else comes back unchanged. */
  aliases: Record<string, string> = {};
  /** Runs when open() is called, e.g. to attach the document's panel. */
  onOpen?: () => void;
  constructor(readonly log: CallLog = []) {}
  async canonical(absPath: string): Promise<string> {
    return this.aliases[absPath] ?? absPath;
  }
  async openState(absPath: string): Promise<OpenState> {
    this.log.push(`openState ${absPath}`);
    return this.state;
  }
  async close(absPath: string): Promise<void> {
    this.log.push(`close ${absPath}`);
  }
  async open(absPath: string): Promise<void> {
    this.log.push(`open ${absPath}`);
    this.onOpen?.();
  }
  async saveAs(doc: { path: string; name: string }, dest: string): Promise<void> {
    this.log.push(`saveAs ${doc.path || doc.name} -> ${dest}`);
  }
}
