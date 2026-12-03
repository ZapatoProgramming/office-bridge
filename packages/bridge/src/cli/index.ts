#!/usr/bin/env node
import { ensureDaemon, runDaemon, stopDaemon } from "./daemon-control.js";
import { VERSION } from "./paths.js";
import { setup, status, uninstall } from "./setup.js";
import { runShim } from "./shim.js";
import { codexApproval, parseApprovalMode } from "./codex-approval.js";

const HELP = `office-bridge ${VERSION} — live Word editing for coding agents

Usage:
  office-bridge setup [--port N] [--codex-approval approve|prompt]
                                  Install the certificate/add-in; optionally choose Codex approvals
  office-bridge codex-approval [status|approve|prompt]
                                  Show/change Office Bridge approvals in Codex only
  office-bridge mcp                MCP server over stdio (configure your agent with this)
  office-bridge start | stop       Start or stop the background daemon
  office-bridge status             Show daemon, certificate, add-in and Codex approval status
  office-bridge uninstall          Remove the add-in, certificate and ~/.office-bridge
`;

function checkNode(): void {
  const [major = 0, minor = 0] = process.versions.node.split(".").map(Number);
  if (major < 22 || (major === 22 && minor < 19)) {
    throw new Error(`Office Bridge needs Node.js 22.19 or newer; this is ${process.versions.node}.`);
  }
}

async function main(argv: string[]): Promise<void> {
  checkNode();
  const [cmd, ...rest] = argv;
  switch (cmd) {
    case "mcp":
      return runShim();
    case "run":
      return runDaemon();
    case "start":
      await ensureDaemon();
      return status();
    case "stop":
      console.log((await stopDaemon()) ? "Daemon stopped." : "Daemon was not running.");
      return;
    case "status":
      return status();
    case "setup":
      return setup(rest, console.log, !!process.stdin.isTTY && !!process.stdout.isTTY);
    case "codex-approval":
      if (rest.length > 1) throw new Error("Usage: office-bridge codex-approval [status|approve|prompt]");
      await codexApproval(rest[0] === undefined || rest[0] === "status" ? undefined : parseApprovalMode(rest[0]));
      return;
    case "uninstall":
      return uninstall();
    case "--version":
    case "version":
      console.log(VERSION);
      return;
    default:
      process.stdout.write(HELP);
      if (cmd && cmd !== "help" && cmd !== "--help") process.exitCode = 1;
  }
}

main(process.argv.slice(2)).catch((err: unknown) => {
  console.error(`office-bridge: ${err instanceof Error ? err.message : String(err)}`);
  process.exit(1);
});
