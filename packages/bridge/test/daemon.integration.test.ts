import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StreamableHTTPClientTransport } from "@modelcontextprotocol/sdk/client/streamableHttp.js";
import { ADDIN_HELLO, ADDIN_WELCOME, RpcPeer, serveDocumentHost } from "@office-bridge/core";
import { mkdtempSync, writeFileSync } from "node:fs";
import { request } from "node:https";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { generate } from "selfsigned";
import { Agent, fetch as undiciFetch } from "undici";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import WebSocket from "ws";
import { FakeHost, hello } from "../../core/test/fakes.js";
import { startDaemon, type RunningDaemon } from "../src/daemon/server.js";
import { silentLogger } from "../src/logger.js";

const TOKEN = "t".repeat(64);

let daemon: RunningDaemon;
let base: string;
let certPem: string;
let keyPem: string;
let staticDir: string;
let trusting: Agent;

/** fetch that trusts only the throwaway test certificate (verification stays on). */
const get = (url: string, init: RequestInit = {}) =>
  undiciFetch(url, { ...(init as object), dispatcher: trusting } as Parameters<typeof undiciFetch>[1]);

/**
 * Status of a GET sent with a chosen Host header. undici's fetch drops a Host header set by the
 * caller, so this uses node:https. servername stays "localhost": node:https otherwise takes it from
 * the Host header and the certificate check would fail before the request reaches the daemon.
 */
function statusWithHost(path: string, host: string): Promise<number> {
  return new Promise((resolve, reject) => {
    const req = request(
      { hostname: "localhost", port: daemon.port, path, headers: { Host: host }, servername: "localhost", ca: certPem },
      (res) => {
        res.resume();
        resolve(res.statusCode ?? 0);
      },
    );
    req.on("error", reject);
    req.end();
  });
}

async function boot(): Promise<RunningDaemon> {
  return startDaemon({
    port: 0,
    tls: { key: keyPem, cert: certPem },
    token: TOKEN,
    staticDir,
    config: { allowScripts: true, newDocTimeoutMs: 100 },
    logger: silentLogger,
    version: "test",
    addinId: "823df7f1-57bb-43f6-a499-0c88ad80c614",
  });
}

beforeAll(async () => {
  const pems = await generate([{ name: "commonName", value: "localhost" }], { algorithm: "sha256" });
  certPem = pems.cert;
  keyPem = pems.private;
  trusting = new Agent({ connect: { ca: certPem } });
  staticDir = mkdtempSync(join(tmpdir(), "office-bridge-static-"));
  writeFileSync(join(staticDir, "taskpane.html"), "<!doctype html><title>pane</title>");
  daemon = await boot();
  base = `https://localhost:${daemon.port}`;
});

afterAll(async () => {
  await daemon?.close();
});

function connectFakeAddin(origin: string): Promise<{ ws: WebSocket; host: FakeHost; id: string }> {
  return new Promise((resolve, reject) => {
    const ws = new WebSocket(`wss://localhost:${daemon.port}/addin`, { origin, ca: certPem });
    const host = new FakeHost();
    ws.on("error", reject);
    ws.on("unexpected-response", (_req, res) => reject(new Error(`HTTP ${res.statusCode}`)));
    ws.on("open", () => {
      const peer = new RpcPeer({
        send: (t) => ws.send(t),
        onMessage: (cb) => ws.on("message", (d) => cb(d.toString())),
        onClose: (cb) => ws.on("close", cb),
      });
      serveDocumentHost(peer, host);
      peer.onNotification(ADDIN_WELCOME, (p) => resolve({ ws, host, id: (p as { id: string }).id }));
      peer.notify(ADDIN_HELLO, hello({ sessionKey: `s-${Math.random()}` }));
    });
  });
}

async function mcpClient(): Promise<Client> {
  const client = new Client({ name: "test", version: "1" });
  const transport = new StreamableHTTPClientTransport(new URL(`${base}/mcp`), {
    requestInit: { headers: { Authorization: `Bearer ${TOKEN}` } },
    fetch: get as unknown as typeof fetch,
  });
  await client.connect(transport);
  return client;
}

describe("daemon", () => {
  it("answers /health without a token", async () => {
    const res = await get(`${base}/health`);
    expect(res.status).toBe(200);
    expect(await res.json()).toMatchObject({ name: "office-bridge" });
  });

  it("serves the task pane", async () => {
    const res = await get(`${base}/taskpane.html`);
    expect(res.status).toBe(200);
    expect(await res.text()).toContain("pane");
  });

  it("does not serve files outside the static directory", async () => {
    const res = await get(`${base}/..%2F..%2Fetc%2Fpasswd`);
    expect(res.status).toBe(404);
  });

  it("rejects /mcp without the token", async () => {
    const res = await get(`${base}/mcp`, { method: "POST", body: "{}" });
    expect(res.status).toBe(401);
  });

  it("rejects requests with a foreign Host header", async () => {
    expect(await statusWithHost("/health", `attacker.com:${daemon.port}`)).toBe(403);
    expect(await statusWithHost("/taskpane.html", `localhost.attacker.com:${daemon.port}`)).toBe(403);
  });

  it("accepts the same request with a loopback Host header", async () => {
    expect(await statusWithHost("/health", `localhost:${daemon.port}`)).toBe(200);
    expect(await statusWithHost("/health", `127.0.0.1:${daemon.port}`)).toBe(200);
  });

  it("refuses an add-in socket from a foreign origin", async () => {
    await expect(connectFakeAddin("https://evil.com")).rejects.toThrow(/403/);
  });

  it("lists every tool and routes apply_edits to the connected document", async () => {
    const { ws, host, id } = await connectFakeAddin(`https://localhost:${daemon.port}`);
    const client = await mcpClient();

    const tools = await client.listTools();
    expect(tools.tools.map((t) => t.name)).toContain("apply_edits");
    expect(tools.tools.map((t) => t.name)).toContain("open_document");
    expect(tools.tools).toHaveLength(15);

    const res = await client.callTool({
      name: "apply_edits",
      arguments: { doc: id, ops: [{ op: "delete", ids: ["p1"] }] },
    });
    expect(res.isError).toBeFalsy();
    expect(host.called("apply")).toBe(1);

    await client.close();
    ws.close();
  });

  it("returns typed errors as isError results", async () => {
    const client = await mcpClient();
    const res = await client.callTool({ name: "read_document", arguments: { doc: "doc99" } });
    expect(res.isError).toBe(true);
    const text = (res.content as Array<{ text: string }>)[0]?.text ?? "";
    expect(JSON.parse(text).error.code).toBe("DOCUMENT_GONE");
    await client.close();
  });
});

describe("daemon shutdown", () => {
  it("POST /shutdown with the token stops the server", async () => {
    const other = await boot();
    const url = `https://localhost:${other.port}`;
    const denied = await get(`${url}/shutdown`, { method: "POST" });
    expect(denied.status).toBe(401);
    const ok = await get(`${url}/shutdown`, { method: "POST", headers: { Authorization: `Bearer ${TOKEN}` } });
    expect(ok.status).toBe(200);
    await other.closed;
    await expect(get(`${url}/health`)).rejects.toThrow();
  });
});
