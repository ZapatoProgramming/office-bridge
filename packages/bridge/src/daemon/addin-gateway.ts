import {
  ADDIN_HELLO,
  ADDIN_WELCOME,
  PROTOCOL_VERSION,
  RpcPeer,
  createRemoteHost,
  type DocumentRegistry,
  type Hello,
  type RpcChannel,
} from "@office-bridge/core";
import WebSocket from "ws";
import type { Logger } from "../logger.js";

const HELLO_TIMEOUT_MS = 5_000;
const PING_INTERVAL_MS = 20_000;

function isHello(p: unknown): p is Hello {
  const h = p as Partial<Hello> | undefined;
  return !!h && h.app === "word" && typeof h.sessionKey === "string" && typeof h.capabilities === "object";
}

/** Turns each add-in WebSocket into a registered document whose host calls travel over RPC. */
export function createAddinGateway(registry: DocumentRegistry, logger: Logger) {
  const sockets = new Set<WebSocket>();

  function accept(ws: WebSocket): void {
    sockets.add(ws);
    const channel: RpcChannel = {
      send: (text) => {
        if (ws.readyState === WebSocket.OPEN) ws.send(text);
      },
      onMessage: (cb) => ws.on("message", (data) => cb(data.toString())),
      onClose: (cb) => ws.on("close", cb),
    };
    const peer = new RpcPeer(channel);

    const helloTimer = setTimeout(() => ws.close(4000, "expected hello"), HELLO_TIMEOUT_MS);

    let alive = true;
    ws.on("pong", () => {
      alive = true;
    });
    const ping = setInterval(() => {
      if (!alive) {
        ws.terminate();
        return;
      }
      alive = false;
      ws.ping();
    }, PING_INTERVAL_MS);

    ws.on("close", () => {
      clearTimeout(helloTimer);
      clearInterval(ping);
      sockets.delete(ws);
    });

    peer.onNotification(ADDIN_HELLO, (params) => {
      clearTimeout(helloTimer);
      if (!isHello(params) || params.protocol !== PROTOCOL_VERSION) {
        logger.error("addin.bad_hello", { params: params as Record<string, unknown> });
        ws.close(4001, "unsupported add-in protocol; reload the panel");
        return;
      }
      const host = createRemoteHost(peer);
      const entry = registry.attach(params, host);
      peer.notify(ADDIN_WELCOME, { id: entry.id });
      logger.info("addin.connected", { doc: entry.id, title: params.title, platform: params.platform });
      ws.on("close", () => {
        registry.detach(params.sessionKey, undefined, host);
        logger.info("addin.disconnected", { doc: entry.id });
      });
    });
  }

  function closeAll(): void {
    for (const ws of sockets) ws.terminate();
    sockets.clear();
  }

  return { accept, closeAll };
}
