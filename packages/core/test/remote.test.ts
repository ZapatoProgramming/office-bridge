import { describe, expect, it } from "vitest";
import { countPdfPages } from "../src/kernel/base64.js";
import { BridgeError } from "../src/kernel/errors.js";
import { createRemoteHost, serveDocumentHost } from "../src/kernel/remote.js";
import { RpcPeer } from "../src/kernel/rpc.js";
import { FakeHost } from "./fakes.js";
import { channelPair } from "./helpers.js";

function connected() {
  const [ca, cb] = channelPair();
  const host = new FakeHost();
  serveDocumentHost(new RpcPeer(cb), host);
  return { host, remote: createRemoteHost(new RpcPeer(ca)) };
}

describe("remote DocumentHost over RPC", () => {
  it("forwards apply and returns the host's result", async () => {
    const { host, remote } = connected();
    const res = await remote.apply({
      ops: [{ op: "delete", ids: ["p1"] }],
      follow: false,
      on_error: "rollback",
    });
    expect(res.applied).toBe(1);
    expect(host.called("apply")).toBe(1);
  });

  it("forwards setMetadata with a null value", async () => {
    const { host, remote } = connected();
    host.metadata = { a: "1" };
    await remote.setMetadata("a", null);
    expect(host.metadata).toEqual({});
  });

  it("delivers a host BridgeError with its code", async () => {
    const { host, remote } = connected();
    host.applyImpl = async () => {
      throw new BridgeError("STALE_BLOCK", "p3 changed", { details: { ids: ["p3"] } });
    };
    const err = await remote
      .apply({ ops: [{ op: "delete", ids: ["p3"] }], follow: false, on_error: "rollback" })
      .catch((e) => e);
    expect(err).toBeInstanceOf(BridgeError);
    expect(err.code).toBe("STALE_BLOCK");
    expect(err.details).toEqual({ ids: ["p3"] });
  });
});

describe("countPdfPages", () => {
  it("counts page objects and ignores the /Pages tree node", () => {
    const pdf = "%PDF-1.7\n1 0 obj <</Type /Pages /Count 2>> endobj\n2 0 obj <</Type /Page>> endobj\n3 0 obj <</Type/Page /Parent 1 0 R>> endobj";
    const b64 = btoaLatin1(pdf);
    expect(countPdfPages(b64)).toBe(2);
  });
});

function btoaLatin1(s: string): string {
  return Buffer.from(s, "latin1").toString("base64");
}
