import { StreamableHTTPClientTransport } from "@modelcontextprotocol/sdk/client/streamableHttp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { existsSync } from "node:fs";
import { loadConfig, readOrCreateToken } from "../config.js";
import { certPaths, isCaTrusted, trustedFetch } from "../tls.js";
import { ensureDaemon } from "./daemon-control.js";
import { VERSION } from "./paths.js";
import { createSetupServer, setupNeeded } from "./setup-server.js";
import { setup } from "./setup.js";
import { sideloadState } from "./sideload.js";
import { relayMessages } from "./relay.js";

const log = (...args: unknown[]) => console.error("[office-bridge]", ...args);

/**
 * `office-bridge mcp`: what every agent launches. Speaks MCP over stdio and relays each message
 * to the shared daemon, starting it if needed. stdout carries MCP only.
 */
export async function runShim(): Promise<void> {
  const config = loadConfig();
  const caExists = existsSync(certPaths().caCert);
  const state = {
    caExists,
    trusted: caExists && isCaTrusted(),
    addin: config.addinId ? sideloadState(config.addinId) : ("missing" as const),
  };
  if (setupNeeded(state)) {
    // Not set up yet: offer the agent a setup tool instead of Word tools that couldn't work.
    log("not set up on this computer; serving the setup tool");
    await createSetupServer((say, autoApprove) => setup(
      autoApprove === undefined ? [] : ["--codex-approval", autoApprove ? "approve" : "prompt"], say,
    ), VERSION).connect(new StdioServerTransport());
    return;
  }
  const { port } = config;
  await ensureDaemon();

  const stdio = new StdioServerTransport();
  const http = new StreamableHTTPClientTransport(new URL(`https://localhost:${port}/mcp`), {
    requestInit: { headers: { Authorization: `Bearer ${readOrCreateToken()}` } },
    fetch: trustedFetch(),
  });
  relayMessages(stdio, http, log);

  http.onerror = (err) => log("daemon connection error:", err.message);
  stdio.onerror = (err) => log("stdio error:", err.message);

  const shutdown = () => {
    void http.close().finally(() => process.exit(0));
  };
  stdio.onclose = shutdown;
  process.stdin.on("end", shutdown);

  await http.start();
  await stdio.start();
}
