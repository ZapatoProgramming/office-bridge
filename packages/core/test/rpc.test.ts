import { describe, expect, it } from "vitest";
import { BridgeError } from "../src/kernel/errors.js";
import { RpcPeer } from "../src/kernel/rpc.js";
import { channelPair } from "./helpers.js";

describe("RpcPeer", () => {
  it("round-trips a request to a registered handler", async () => {
    const [ca, cb] = channelPair();
    const client = new RpcPeer(ca);
    const server = new RpcPeer(cb);
    server.handle("math.add", async (p) => {
      const { a, b } = p as { a: number; b: number };
      return a + b;
    });

    await expect(client.request<number>("math.add", { a: 2, b: 3 })).resolves.toBe(5);
  });

  it("rebuilds a typed BridgeError thrown by the remote handler", async () => {
    const [ca, cb] = channelPair();
    const client = new RpcPeer(ca);
    const server = new RpcPeer(cb);
    server.handle("doc.touch", async () => {
      throw new BridgeError("BLOCK_NOT_FOUND", "p9 does not exist", { details: { id: "p9" } });
    });

    const err = await client.request("doc.touch").catch((e) => e);
    expect(err).toBeInstanceOf(BridgeError);
    expect(err.code).toBe("BLOCK_NOT_FOUND");
    expect(err.details).toEqual({ id: "p9" });
  });

  it("maps an unknown method to INVALID_OP", async () => {
    const [ca, cb] = channelPair();
    const client = new RpcPeer(ca);
    new RpcPeer(cb);

    const err = await client.request("nope").catch((e) => e);
    expect(err.code).toBe("INVALID_OP");
  });

  it("fails with TIMEOUT when no response arrives in time", async () => {
    const [ca, cb] = channelPair();
    const client = new RpcPeer(ca);
    const server = new RpcPeer(cb);
    server.handle("slow", () => new Promise(() => {}));

    const err = await client.request("slow", undefined, 20).catch((e) => e);
    expect(err.code).toBe("TIMEOUT");
  });

  it("fails pending requests with DOCUMENT_GONE when the channel closes", async () => {
    const [ca, cb] = channelPair();
    const client = new RpcPeer(ca);
    const server = new RpcPeer(cb);
    server.handle("slow", () => new Promise(() => {}));

    const pending = client.request("slow", undefined, 5000).catch((e) => e);
    ca.close();
    const err = await pending;
    expect(err.code).toBe("DOCUMENT_GONE");
  });

  it("delivers notifications to subscribers", async () => {
    const [ca, cb] = channelPair();
    const client = new RpcPeer(ca);
    const server = new RpcPeer(cb);
    const got = new Promise((resolve) => server.onNotification("addin.hello", resolve));

    client.notify("addin.hello", { title: "Doc" });
    await expect(got).resolves.toEqual({ title: "Doc" });
  });
});
