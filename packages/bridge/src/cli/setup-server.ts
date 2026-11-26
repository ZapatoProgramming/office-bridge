import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import type { SideloadState } from "./sideload.js";

/** The agent gets the Word tools only once the certificate is trusted and the add-in is in Word. */
export function setupNeeded(s: { caExists: boolean; trusted: boolean; addin: SideloadState }): boolean {
  // "unknown": macOS may keep us from reading Word's folder; don't block on what we can't see.
  return !s.caExists || !s.trusted || s.addin === "missing";
}

const INSTRUCTIONS = `Office Bridge is not set up on this computer yet, so its Word tools aren't available.
Call setup once, after telling the user that it trusts a local certificate (their system asks them to confirm) and installs the Word add-in.
Then relay the steps it returns: the user reopens Word and clicks Home → Office Bridge, and the office MCP server is reconnected to load the Word tools.`;

const NEXT = `Next:
1. Quit Word completely, open it again, open a document and click Home → Office Bridge.
2. Reconnect the office MCP server to load the Word tools: in Claude Code, run /mcp and reconnect "office", or start a new session.`;

/** The MCP server the agent sees until setup is done: a single tool that runs it. */
export function createSetupServer(runSetup: (say: (line: string) => void) => Promise<void>, version: string): McpServer {
  const server = new McpServer({ name: "office-bridge", version }, { instructions: INSTRUCTIONS });
  server.registerTool(
    "setup",
    {
      description:
        "Set up Office Bridge on this computer, once: creates a local HTTPS certificate and asks the user's system to trust it " +
        "(the user confirms in a system dialog), then installs the Word add-in. Tell the user before calling it. " +
        "Returns the steps the user follows next.",
      inputSchema: {},
    },
    async () => {
      const lines: string[] = [];
      try {
        await runSetup((line) => lines.push(line));
        return { content: [{ type: "text", text: `${lines.join("\n")}\n\n${NEXT}` }] };
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        return { isError: true, content: [{ type: "text", text: `${lines.join("\n")}\n\nSetup failed: ${message}` }] };
      }
    },
  );
  return server;
}
