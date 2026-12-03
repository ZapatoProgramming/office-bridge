import type { JSONRPCMessage } from "@modelcontextprotocol/sdk/types.js";

/** The agent side: the shim's stdio transport. */
export interface Downstream {
  send(msg: JSONRPCMessage): Promise<void>;
  onmessage?: (msg: JSONRPCMessage) => void;
}

/** The daemon side: the shim's Streamable HTTP client transport. */
export interface Upstream extends Downstream {
  setProtocolVersion(version: string): void;
  close?(): Promise<void>;
}

type Id = string | number;

export interface RelayOptions {
  /**
   * A fresh connection to the daemon (started again if it isn't running). With it, a lost MCP
   * session (the daemon restarted, "Session not found") is replaced without the agent noticing:
   * the relay replays the agent's initialize on the new connection and sends the message again.
   */
  reconnect?: () => Promise<Upstream>;
  /** How long to wait for the daemon to answer the replayed initialize. */
  reinitTimeoutMs?: number;
}

export interface Relay {
  /** The connection in use now. */
  upstream(): Upstream;
}

const INTERNAL = "office-bridge-reinit-";

/**
 * Relays MCP messages between the agent and the daemon.
 *
 * The HTTP transport learns the session id from the daemon's answer to `initialize`. A message
 * sent before that answer carries no session and the daemon rejects it ("Server not initialized"),
 * so messages that arrive while an initialize is in flight wait for its answer.
 */
export function relayMessages(
  agent: Downstream,
  first: Upstream,
  log: (...args: unknown[]) => void,
  opts: RelayOptions = {},
): Relay {
  let daemon = first;
  let ready: Promise<void> = Promise.resolve();
  const pendingInit = new Map<Id, () => void>();
  /** The agent's initialize and whether it completed, to replay on a new connection. */
  let initRequest: JSONRPCMessage | undefined;
  let initialized = false;
  let protocolVersion: string | undefined;
  /** Requests sent to the daemon and not answered yet, by connection. */
  const inFlight = new Map<Id, Upstream>();
  let recovering: Promise<boolean> | undefined;
  let reinitCount = 0;
  const reinitWaiters = new Map<Id, (msg: JSONRPCMessage) => void>();

  const release = (id: Id) => {
    pendingInit.get(id)?.();
    pendingInit.delete(id);
  };

  const fail = (msg: JSONRPCMessage, err: unknown) => {
    if ("method" in msg && "id" in msg) {
      release(msg.id);
      inFlight.delete(msg.id);
      void agent.send({
        jsonrpc: "2.0",
        id: msg.id,
        error: { code: -32603, message: `Office Bridge daemon unreachable: ${String(err)}. Run: office-bridge status` },
      });
    }
  };

  const attach = (up: Upstream) => {
    up.onmessage = (msg) => {
      if (!("method" in msg) && "id" in msg && msg.id !== undefined && msg.id !== null) {
        const waiter = reinitWaiters.get(msg.id);
        if (waiter) {
          reinitWaiters.delete(msg.id);
          waiter(msg);
          return;
        }
        inFlight.delete(msg.id);
        if (pendingInit.has(msg.id)) {
          if ("result" in msg) {
            const version = (msg.result as { protocolVersion?: unknown }).protocolVersion;
            if (typeof version === "string") {
              protocolVersion = version;
              up.setProtocolVersion(version);
            }
            initialized = true;
          }
          release(msg.id);
        }
      }
      void agent.send(msg);
    };
  };

  /** A new connection, initialized as the agent initialized the old one. True when it worked. */
  const recover = async (): Promise<boolean> => {
    if (!opts.reconnect || !initRequest || !initialized) return false;
    const old = daemon;
    try {
      const up = await opts.reconnect();
      attach(up);
      const id = `${INTERNAL}${++reinitCount}`;
      const answered = new Promise<JSONRPCMessage>((resolve, reject) => {
        reinitWaiters.set(id, resolve);
        setTimeout(() => {
          reinitWaiters.delete(id);
          reject(new Error("the daemon didn't answer initialize"));
        }, opts.reinitTimeoutMs ?? 10_000);
      });
      await up.send({ ...(initRequest as object), id } as JSONRPCMessage);
      const answer = await answered;
      if (!("result" in answer)) throw new Error("the daemon refused initialize");
      const version = (answer.result as { protocolVersion?: unknown }).protocolVersion;
      if (typeof version === "string") up.setProtocolVersion(version);
      else if (protocolVersion) up.setProtocolVersion(protocolVersion);
      await up.send({ jsonrpc: "2.0", method: "notifications/initialized" });
      daemon = up;
      // Calls running on the lost session will never be answered: tell the agent instead of hanging.
      for (const [reqId, conn] of [...inFlight]) {
        if (conn !== old) continue;
        inFlight.delete(reqId);
        void agent.send({
          jsonrpc: "2.0",
          id: reqId,
          error: {
            code: -32603,
            message:
              "The Office Bridge daemon restarted while this call was running. Check the document (read_document) before retrying it.",
          },
        });
      }
      void old.close?.().catch(() => undefined);
      log("reconnected to the daemon with a new session");
      return true;
    } catch (err) {
      log("reconnect failed:", err);
      return false;
    }
  };

  const send = async (msg: JSONRPCMessage, via: Upstream) => {
    const id = "method" in msg && "id" in msg ? msg.id : undefined;
    if (id !== undefined) inFlight.set(id, via);
    try {
      await via.send(msg);
    } catch (err) {
      // Never reached the daemon: it isn't running there.
      if (id !== undefined) inFlight.delete(id);
      throw err;
    }
  };

  const forward = async (msg: JSONRPCMessage): Promise<void> => {
    try {
      await send(msg, daemon);
    } catch (err) {
      const isInit = "method" in msg && msg.method === "initialize";
      if (!isInit && opts.reconnect && initialized) {
        log("daemon connection lost:", err);
        if (!recovering) {
          recovering = recover().finally(() => {
            recovering = undefined;
          });
        }
        const before = ready;
        const done = recovering;
        ready = done.then(() => before).then(() => undefined);
        if (await done) {
          try {
            await send(msg, daemon);
            return;
          } catch (again) {
            log("relay failed after reconnecting:", again);
            fail(msg, again);
            return;
          }
        }
      } else log("relay failed:", err);
      fail(msg, err);
    }
  };

  agent.onmessage = (msg) => {
    if ("method" in msg && msg.method === "initialize" && "id" in msg) {
      initRequest = msg;
      initialized = false;
      const before = ready;
      ready = new Promise<void>((resolve) => pendingInit.set(msg.id, resolve));
      void before.then(() => forward(msg));
      return;
    }
    void ready.then(() => forward(msg));
  };

  attach(first);
  return { upstream: () => daemon };
}
