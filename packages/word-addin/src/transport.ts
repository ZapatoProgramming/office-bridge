import type { RpcChannel } from "@office-bridge/core";

export type ConnectionState = "connecting" | "open" | "closed";

/** WebSocket to the daemon, reconnecting with backoff (0.5 s → 10 s). Each open socket is a new channel. */
export function connect(url: string, onChannel: (ch: RpcChannel) => void, onState: (s: ConnectionState) => void): void {
  let delay = 500;
  const open = () => {
    onState("connecting");
    const ws = new WebSocket(url);
    const messageCbs: Array<(t: string) => void> = [];
    const closeCbs: Array<() => void> = [];
    ws.onopen = () => {
      delay = 500;
      onState("open");
      onChannel({
        send: (text) => {
          if (ws.readyState === WebSocket.OPEN) ws.send(text);
        },
        onMessage: (cb) => messageCbs.push(cb),
        onClose: (cb) => closeCbs.push(cb),
      });
    };
    ws.onmessage = (e) => messageCbs.forEach((cb) => cb(String(e.data)));
    ws.onclose = () => {
      closeCbs.forEach((cb) => cb());
      onState("closed");
      setTimeout(open, delay);
      delay = Math.min(delay * 2, 10_000);
    };
  };
  open();
}
