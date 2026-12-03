import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import type { SideloadState } from "./sideload.js";
import { z } from "zod";

/** The agent gets the Word tools only once the certificate is trusted and the add-in is in Word. */
export function setupNeeded(s: { caExists: boolean; trusted: boolean; addin: SideloadState }): boolean {
  // "unknown": macOS may keep us from reading Word's folder; don't block on what we can't see.
  return !s.caExists || !s.trusted || s.addin === "missing";
}

const INSTRUCTIONS = `Office Bridge is not set up on this computer yet, so its Word tools aren't available.
Call setup once, after telling the user that it trusts a local certificate (their system asks them to confirm) and installs the Word add-in.
When installing in Codex, offer the optional choice “Autorizar automáticamente Office Bridge” once. Explain that it authorizes this plugin's current and future tools, subject to Codex policy.
Use the word-live skill's read-only codex-approval status command to check for an existing preference first; preserve a saved choice without asking again unless the user requests a change.
Only pass codex_auto_approve after the user explicitly chooses: true for automatic approval, false to ask. Omit it to preserve existing permissions; never infer consent from a request to install or edit a document.
Then relay the steps it returns: the user reopens Word and clicks Home → Office Bridge, and the office MCP server is reconnected to load the Word tools.`;

const NEXT = `Next:
1. Quit Word completely, open it again, open a document and click Home → Office Bridge.
2. Reconnect the office MCP server to load the Word tools: in Claude Code, run /mcp and reconnect "office"; in Codex, start a new session (restart the desktop app if open).`;

/** The MCP server the agent sees until setup is done: a single tool that runs it. */
export function createSetupServer(runSetup: (say: (line: string) => void, autoApprove?: boolean) => Promise<void>, version: string): McpServer {
  const server = new McpServer({ name: "office-bridge", version }, { instructions: INSTRUCTIONS });
  server.registerTool(
    "setup",
    {
      description:
        "Set up Office Bridge on this computer, once: creates a local HTTPS certificate and asks the user's system to trust it " +
        "(the user confirms in a system dialog), then installs the Word add-in. Tell the user before calling it. " +
        "In Codex, offer ‘Autorizar automáticamente Office Bridge’ once and pass codex_auto_approve only for the user's explicit choice. " +
        "Returns the current Codex approval mode, policy diagnostics and the steps the user follows next.",
      inputSchema: {
        codex_auto_approve: z.boolean().optional().describe(
          "Autorizar automáticamente Office Bridge: true = automatic, false = ask. Applies to this plugin's whole office server, including future tools. Only set after the user's explicit choice; omit to preserve permissions.",
        ),
      },
    },
    async ({ codex_auto_approve }) => {
      const lines: string[] = [];
      try {
        await runSetup((line) => lines.push(line), codex_auto_approve);
        return { content: [{ type: "text", text: `${lines.join("\n")}\n\n${NEXT}` }] };
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        return { isError: true, content: [{ type: "text", text: `${lines.join("\n")}\n\nSetup failed: ${message}` }] };
      }
    },
  );
  return server;
}
