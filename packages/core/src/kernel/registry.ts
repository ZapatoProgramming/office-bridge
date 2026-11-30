import { BridgeError } from "./errors.js";
import type { DocumentHost } from "./host.js";
import type { Hello } from "./protocol.js";
import { UndoJournal } from "./undo-journal.js";

export interface DocEntry {
  readonly id: string;
  hello: Hello;
  host: DocumentHost;
  readonly journal: UndoJournal<unknown>;
  connected: boolean;
  nextBatch(): string;
}

/** Connected documents, their per-document operation queue and their undo journal. */
export class DocumentRegistry {
  private readonly entries = new Map<string, DocEntry>();
  private readonly bySession = new Map<string, string>();
  private readonly removals = new Map<string, unknown>();
  private readonly queues = new Map<string, Promise<unknown>>();
  private readonly waiters = new Set<(e: DocEntry) => void>();
  private counter = 0;

  constructor(private readonly journalDepth = 20) {}

  attach(hello: Hello, host: DocumentHost): DocEntry {
    const knownId = this.bySession.get(hello.sessionKey);
    const known = knownId ? this.entries.get(knownId) : undefined;
    if (known) {
      const timer = this.removals.get(known.id);
      if (timer !== undefined) clearTimeout(timer);
      this.removals.delete(known.id);
      known.hello = hello;
      known.host = host;
      known.connected = true;
      return known;
    }

    let batches = 0;
    const entry: DocEntry = {
      id: `doc${++this.counter}`,
      hello,
      host,
      journal: new UndoJournal<unknown>(this.journalDepth),
      connected: true,
      nextBatch: () => `b${++batches}`,
    };
    this.entries.set(entry.id, entry);
    this.bySession.set(hello.sessionKey, entry.id);
    for (const w of this.waiters) w(entry);
    return entry;
  }

  /**
   * Marks a document disconnected; forgets it (and its undo stack) after the grace period.
   * With `host`, only detaches if that host is still the current one (an old socket closing
   * after the panel already reconnected must not disconnect the document).
   */
  detach(sessionKey: string, graceMs = 30_000, host?: DocumentHost): void {
    const id = this.bySession.get(sessionKey);
    const entry = id ? this.entries.get(id) : undefined;
    if (!entry) return;
    if (host !== undefined && entry.host !== host) return;
    entry.connected = false;
    const previous = this.removals.get(entry.id);
    if (previous !== undefined) clearTimeout(previous);
    const timer = setTimeout(() => {
      this.removals.delete(entry.id);
      if (entry.connected) return;
      this.entries.delete(entry.id);
      this.bySession.delete(sessionKey);
      this.queues.delete(entry.id);
    }, graceMs);
    this.removals.set(entry.id, timer);
  }

  list(): DocEntry[] {
    return [...this.entries.values()].filter((e) => e.connected);
  }

  resolve(doc?: string): DocEntry {
    if (doc !== undefined) {
      const entry = this.entries.get(doc);
      if (!entry || !entry.connected) {
        throw new BridgeError("DOCUMENT_GONE", `Document ${doc} is not connected.`);
      }
      return entry;
    }
    const connected = this.list();
    if (connected.length === 0) {
      throw new BridgeError("NO_DOCUMENT", "No Word document is connected to Office Bridge.");
    }
    if (connected.length > 1) {
      throw new BridgeError("AMBIGUOUS_DOCUMENT", `${connected.length} documents are connected; say which one.`, {
        details: { candidates: connected.map((e) => ({ id: e.id, title: e.hello.title })) },
      });
    }
    return connected[0]!;
  }

  /** Runs tasks for one document strictly one after another, in arrival order. */
  enqueue<T>(entry: DocEntry, fn: () => Promise<T>): Promise<T> {
    const prev = this.queues.get(entry.id) ?? Promise.resolve();
    const run = prev.then(fn, fn);
    this.queues.set(
      entry.id,
      run.then(
        () => undefined,
        () => undefined,
      ),
    );
    return run;
  }

  /** Resolves with the next document that attaches and isn't in `known`, or undefined on timeout. */
  waitForNew(known: ReadonlySet<string>, timeoutMs: number): Promise<DocEntry | undefined> {
    return this.waitFor((e) => !known.has(e.id), timeoutMs);
  }

  /** Resolves with the first document that attaches from now on and matches, or undefined on timeout. */
  waitFor(match: (e: DocEntry) => boolean | Promise<boolean>, timeoutMs: number): Promise<DocEntry | undefined> {
    return new Promise((resolve) => {
      let done = false;
      const finish = (e: DocEntry | undefined) => {
        if (done) return;
        done = true;
        this.waiters.delete(waiter);
        clearTimeout(timer);
        resolve(e);
      };
      const waiter = (e: DocEntry) => {
        void Promise.resolve()
          .then(() => match(e))
          .then(
            (ok) => {
              if (ok) finish(e);
            },
            () => undefined,
          );
      };
      const timer = setTimeout(() => finish(undefined), timeoutMs);
      this.waiters.add(waiter);
    });
  }
}
