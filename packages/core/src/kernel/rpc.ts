import { BridgeError, fromErrorPayload, toErrorPayload } from "./errors.js";

/** A bidirectional text pipe (a WebSocket, a long-poll pair, an in-memory pair in tests). */
export interface RpcChannel {
  send(text: string): void;
  onMessage(cb: (text: string) => void): void;
  onClose(cb: () => void): void;
}

type Handler = (params: unknown) => Promise<unknown>;
type NotificationHandler = (params: unknown) => void;

interface Pending {
  resolve: (v: unknown) => void;
  reject: (e: unknown) => void;
  timer: unknown;
}

interface RpcMessage {
  jsonrpc?: "2.0";
  id?: number;
  method?: string;
  params?: unknown;
  result?: unknown;
  error?: { code: number; message: string; data?: unknown };
}

const SERVER_ERROR = -32000;
const METHOD_NOT_FOUND = -32601;

/** JSON-RPC 2.0 peer: both sides can send requests and notifications. */
export class RpcPeer {
  private nextId = 1;
  private readonly pending = new Map<number, Pending>();
  private readonly handlers = new Map<string, Handler>();
  private readonly notificationHandlers = new Map<string, Set<NotificationHandler>>();
  private readonly closeHandlers = new Set<() => void>();
  private readonly timeoutMs: number;
  private closed = false;

  constructor(
    private readonly channel: RpcChannel,
    opts: { timeoutMs?: number } = {},
  ) {
    this.timeoutMs = opts.timeoutMs ?? 30_000;
    channel.onMessage((text) => this.receive(text));
    channel.onClose(() => this.close("channel closed"));
  }

  get isClosed(): boolean {
    return this.closed;
  }

  request<T = unknown>(method: string, params?: unknown, timeoutMs?: number): Promise<T> {
    if (this.closed) {
      return Promise.reject(new BridgeError("DOCUMENT_GONE", "The connection to the document is closed."));
    }
    const id = this.nextId++;
    return new Promise<T>((resolve, reject) => {
      const timer = setTimeout(() => {
        this.pending.delete(id);
        reject(new BridgeError("TIMEOUT", `No answer to ${method} after ${timeoutMs ?? this.timeoutMs} ms.`));
      }, timeoutMs ?? this.timeoutMs);
      this.pending.set(id, { resolve: resolve as (v: unknown) => void, reject, timer });
      this.write({ jsonrpc: "2.0", id, method, params });
    });
  }

  notify(method: string, params?: unknown): void {
    if (!this.closed) this.write({ jsonrpc: "2.0", method, params });
  }

  handle(method: string, fn: Handler): void {
    this.handlers.set(method, fn);
  }

  onNotification(method: string, fn: NotificationHandler): () => void {
    let set = this.notificationHandlers.get(method);
    if (!set) {
      set = new Set();
      this.notificationHandlers.set(method, set);
    }
    set.add(fn);
    return () => set.delete(fn);
  }

  onClose(fn: () => void): void {
    this.closeHandlers.add(fn);
  }

  close(reason = "closed"): void {
    if (this.closed) return;
    this.closed = true;
    for (const [id, p] of this.pending) {
      clearTimeout(p.timer);
      p.reject(new BridgeError("DOCUMENT_GONE", `The connection to the document closed (${reason}).`));
      this.pending.delete(id);
    }
    for (const fn of this.closeHandlers) fn();
  }

  private write(msg: RpcMessage): void {
    this.channel.send(JSON.stringify(msg));
  }

  private receive(text: string): void {
    let msg: RpcMessage;
    try {
      msg = JSON.parse(text) as RpcMessage;
    } catch {
      return;
    }
    if (typeof msg.method === "string") {
      if (typeof msg.id === "number") void this.answer(msg.id, msg.method, msg.params);
      else this.notificationHandlers.get(msg.method)?.forEach((fn) => fn(msg.params));
      return;
    }
    if (typeof msg.id === "number") {
      const p = this.pending.get(msg.id);
      if (!p) return;
      this.pending.delete(msg.id);
      clearTimeout(p.timer);
      if (msg.error) p.reject(fromErrorPayload(msg.error.data ?? msg.error.message));
      else p.resolve(msg.result);
    }
  }

  private async answer(id: number, method: string, params: unknown): Promise<void> {
    const handler = this.handlers.get(method);
    if (!handler) {
      const data = new BridgeError("INVALID_OP", `Unknown method ${method}.`).toJSON();
      this.write({ jsonrpc: "2.0", id, error: { code: METHOD_NOT_FOUND, message: data.message, data } });
      return;
    }
    try {
      const result = await handler(params);
      if (!this.closed) this.write({ jsonrpc: "2.0", id, result: result ?? null });
    } catch (e) {
      const data = toErrorPayload(e);
      if (!this.closed) this.write({ jsonrpc: "2.0", id, error: { code: SERVER_ERROR, message: data.message, data } });
    }
  }
}
