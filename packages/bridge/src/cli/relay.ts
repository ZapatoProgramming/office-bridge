import type { JSONRPCMessage } from "@modelcontextprotocol/sdk/types.js";

/** The agent side: the shim's stdio transport. */
export interface Downstream {
  send(msg: JSONRPCMessage): Promise<void>;
  onmessage?: (msg: JSONRPCMessage) => void;
}

/** The daemon side: the shim's Streamable HTTP client transport. */
export interface Upstream extends Downstream {
  setProtocolVersion(version: string): void;
}

type Id = string | number;

/**
 * Relays MCP messages between the agent and the daemon.
 *
 * The HTTP transport learns the session id from the daemon's answer to `initialize`. A message
 * sent before that answer carries no session and the daemon rejects it ("Server not initialized"),
 * so messages that arrive while an initialize is in flight wait for its answer.
 */
export function relayMessages(agent: Downstream, daemon: Upstream, log: (...args: unknown[]) => void): void {
  let ready: Promise<void> = Promise.resolve();
  const pendingInit = new Map<Id, () => void>();

  const release = (id: Id) => {
    pendingInit.get(id)?.();
    pendingInit.delete(id);
  };

  const forward = async (msg: JSONRPCMessage): Promise<void> => {
    try {
      await daemon.send(msg);
    } catch (err) {
      log("relay failed:", err);
      if ("method" in msg && "id" in msg) {
        release(msg.id);
        void agent.send({
          jsonrpc: "2.0",
          id: msg.id,
          error: { code: -32603, message: `Office Bridge daemon unreachable: ${String(err)}. Run: office-bridge status` },
        });
      }
    }
  };

  agent.onmessage = (msg) => {
    if ("method" in msg && msg.method === "initialize" && "id" in msg) {
      const before = ready;
      ready = new Promise<void>((resolve) => pendingInit.set(msg.id, resolve));
      void before.then(() => forward(msg));
      return;
    }
    void ready.then(() => forward(msg));
  };

  daemon.onmessage = (msg) => {
    if (!("method" in msg) && "id" in msg && msg.id !== undefined && msg.id !== null && pendingInit.has(msg.id)) {
      if ("result" in msg) {
        const version = (msg.result as { protocolVersion?: unknown }).protocolVersion;
        if (typeof version === "string") daemon.setProtocolVersion(version);
      }
      release(msg.id);
    }
    void agent.send(msg);
  };
}
