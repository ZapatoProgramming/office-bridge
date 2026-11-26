import type { RpcChannel } from "../src/kernel/rpc.js";

/** Two in-memory channels wired to each other. Delivery is async, like a socket. */
export function channelPair(): [RpcChannel & { close(): void }, RpcChannel & { close(): void }] {
  type End = {
    messageCbs: Array<(t: string) => void>;
    closeCbs: Array<() => void>;
    closed: boolean;
  };
  const a: End = { messageCbs: [], closeCbs: [], closed: false };
  const b: End = { messageCbs: [], closeCbs: [], closed: false };

  const make = (self: End, other: End) => ({
    send(text: string) {
      if (self.closed) return;
      queueMicrotask(() => {
        if (!other.closed) other.messageCbs.forEach((cb) => cb(text));
      });
    },
    onMessage(cb: (t: string) => void) {
      self.messageCbs.push(cb);
    },
    onClose(cb: () => void) {
      self.closeCbs.push(cb);
    },
    close() {
      for (const end of [self, other]) {
        if (!end.closed) {
          end.closed = true;
          end.closeCbs.forEach((cb) => cb());
        }
      }
    },
  });

  return [make(a, b), make(b, a)];
}
