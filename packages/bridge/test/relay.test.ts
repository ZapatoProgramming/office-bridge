import type { JSONRPCMessage } from "@modelcontextprotocol/sdk/types.js";
import { describe, expect, it } from "vitest";
import { relayMessages, type Downstream, type Upstream } from "../src/cli/relay.js";

const init = (id: number): JSONRPCMessage => ({
  jsonrpc: "2.0",
  id,
  method: "initialize",
  params: { protocolVersion: "2025-06-18", capabilities: {}, clientInfo: { name: "t", version: "1" } },
});
const initialized: JSONRPCMessage = { jsonrpc: "2.0", method: "notifications/initialized" };
const call = (id: number): JSONRPCMessage => ({ jsonrpc: "2.0", id, method: "tools/call", params: { name: "x" } });
const methodOf = (m: JSONRPCMessage) => ("method" in m ? m.method : `response ${"id" in m ? m.id : "?"}`);
const flush = () => new Promise((r) => setTimeout(r, 0));

class FakeDaemon implements Upstream {
  sent: JSONRPCMessage[] = [];
  protocolVersion: string | undefined;
  fail = false;
  onmessage?: (msg: JSONRPCMessage) => void;
  async send(msg: JSONRPCMessage): Promise<void> {
    if (this.fail) throw new Error("daemon down");
    this.sent.push(msg);
  }
  setProtocolVersion(v: string): void {
    this.protocolVersion = v;
  }
  answer(msg: JSONRPCMessage): void {
    this.onmessage?.(msg);
  }
}

class FakeAgent implements Downstream {
  received: JSONRPCMessage[] = [];
  onmessage?: (msg: JSONRPCMessage) => void;
  async send(msg: JSONRPCMessage): Promise<void> {
    this.received.push(msg);
  }
  say(msg: JSONRPCMessage): void {
    this.onmessage?.(msg);
  }
}

function wire() {
  const agent = new FakeAgent();
  const daemon = new FakeDaemon();
  relayMessages(agent, daemon, () => {});
  return { agent, daemon };
}

describe("relayMessages", () => {
  it("holds messages sent before the initialize response, then relays them in order", async () => {
    const { agent, daemon } = wire();
    agent.say(init(1));
    agent.say(initialized);
    agent.say(call(2));
    await flush();
    expect(daemon.sent.map(methodOf)).toEqual(["initialize"]);

    daemon.answer({ jsonrpc: "2.0", id: 1, result: { protocolVersion: "2025-06-18", capabilities: {}, serverInfo: { name: "s", version: "1" } } });
    await flush();
    expect(daemon.sent.map(methodOf)).toEqual(["initialize", "notifications/initialized", "tools/call"]);
    expect(daemon.protocolVersion).toBe("2025-06-18");
    expect(agent.received.map(methodOf)).toEqual(["response 1"]);
  });

  it("relays at once after initialization", async () => {
    const { agent, daemon } = wire();
    agent.say(init(1));
    await flush();
    daemon.answer({ jsonrpc: "2.0", id: 1, result: { protocolVersion: "2025-06-18", capabilities: {}, serverInfo: { name: "s", version: "1" } } });
    await flush();
    agent.say(call(2));
    agent.say(call(3));
    await flush();
    expect(daemon.sent.map((m) => ("id" in m ? m.id : null))).toEqual([1, 2, 3]);
  });

  it("releases held messages when initialize fails, without setting a protocol version", async () => {
    const { agent, daemon } = wire();
    agent.say(init(1));
    agent.say(call(2));
    await flush();
    daemon.answer({ jsonrpc: "2.0", id: 1, error: { code: -32602, message: "bad version" } });
    await flush();
    expect(daemon.sent.map(methodOf)).toEqual(["initialize", "tools/call"]);
    expect(daemon.protocolVersion).toBeUndefined();
  });

  it("answers requests with an error when the daemon is unreachable, and doesn't hang the queue", async () => {
    const { agent, daemon } = wire();
    daemon.fail = true;
    agent.say(init(1));
    agent.say(initialized);
    agent.say(call(2));
    await flush();
    await flush();
    const errors = agent.received.filter((m) => "error" in m).map((m) => ("id" in m ? m.id : null));
    expect(errors).toEqual([1, 2]);
  });
});

describe("relayMessages reconnects when the daemon loses the session", () => {
  const initResult = (id: number | string): JSONRPCMessage => ({
    jsonrpc: "2.0",
    id,
    result: { protocolVersion: "2025-06-18", capabilities: {}, serverInfo: { name: "s", version: "1" } },
  });

  /** A daemon that answers initialize by itself. */
  class AutoDaemon extends FakeDaemon {
    override async send(msg: JSONRPCMessage): Promise<void> {
      await super.send(msg);
      if ("method" in msg && msg.method === "initialize" && "id" in msg) queueMicrotask(() => this.answer(initResult(msg.id)));
    }
  }

  async function started() {
    const agent = new FakeAgent();
    const first = new FakeDaemon();
    const second = new AutoDaemon();
    let reconnects = 0;
    relayMessages(agent, first, () => {}, {
      reconnect: async () => {
        reconnects++;
        return second;
      },
    });
    agent.say(init(1));
    await flush();
    first.answer(initResult(1));
    agent.say(initialized);
    await flush();
    return { agent, first, second, reconnects: () => reconnects };
  }

  it("replays initialize on a new connection and sends the call again, hiding the reinit from the agent", async () => {
    const { agent, first, second, reconnects } = await started();
    first.fail = true;
    agent.say(call(2));
    for (let i = 0; i < 5; i++) await flush();
    expect(reconnects()).toBe(1);
    expect(second.sent.map(methodOf)).toEqual(["initialize", "notifications/initialized", "tools/call"]);
    expect(second.protocolVersion).toBe("2025-06-18");
    expect(agent.received.map(methodOf)).toEqual(["response 1"]);
    second.answer({ jsonrpc: "2.0", id: 2, result: { content: [] } });
    await flush();
    expect(agent.received.map(methodOf)).toEqual(["response 1", "response 2"]);
  });

  it("answers calls left running on the lost session with an error instead of leaving them hanging", async () => {
    const { agent, first } = await started();
    agent.say(call(2));
    await flush();
    first.fail = true;
    agent.say(call(3));
    for (let i = 0; i < 5; i++) await flush();
    const errors = agent.received.filter((m) => "error" in m).map((m) => ("id" in m ? m.id : null));
    expect(errors).toEqual([2]);
  });

  it("reports the error when reconnecting doesn't work", async () => {
    const agent = new FakeAgent();
    const first = new FakeDaemon();
    relayMessages(agent, first, () => {}, {
      reconnect: async () => {
        throw new Error("no daemon");
      },
    });
    agent.say(init(1));
    await flush();
    first.answer(initResult(1));
    await flush();
    first.fail = true;
    agent.say(call(2));
    for (let i = 0; i < 5; i++) await flush();
    expect(agent.received.filter((m) => "error" in m).map((m) => ("id" in m ? m.id : null))).toEqual([2]);
  });
});
