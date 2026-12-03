import { randomUUID } from "node:crypto";
import type { IncomingMessage, ServerResponse } from "node:http";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StreamableHTTPServerTransport } from "@modelcontextprotocol/sdk/server/streamableHttp.js";
import {
  PartialFailure,
  SERVER_INSTRUCTIONS,
  WithImages,
  toErrorPayload,
  type AnyCommand,
  type CommandContext,
} from "@office-bridge/core";
import type { Logger } from "../logger.js";

interface ToolResult {
  [key: string]: unknown;
  content: Array<{ type: "text"; text: string } | { type: "image"; data: string; mimeType: string }>;
  isError?: boolean;
}

/** A JSON summary first, then the pictures (render_pages), so the agent sees them. */
function imageResult(out: WithImages): ToolResult {
  return {
    content: [
      { type: "text", text: JSON.stringify(out.payload) },
      ...out.images.map((i) => ({ type: "image" as const, data: i.base64, mimeType: i.mimeType })),
    ],
  };
}

function textResult(value: unknown, isError = false): ToolResult {
  const result: ToolResult = { content: [{ type: "text", text: JSON.stringify(value) }] };
  if (isError) result.isError = true;
  return result;
}

/** Maps every core command to an MCP tool, one McpServer + transport per MCP session. */
export function createMcpHandler(deps: {
  catalog: AnyCommand[];
  ctx: CommandContext;
  version: string;
  logger: Logger;
}) {
  const transports = new Map<string, StreamableHTTPServerTransport>();

  function buildServer(): McpServer {
    const server = new McpServer({ name: "office-bridge", version: deps.version }, { instructions: SERVER_INSTRUCTIONS });
    for (const cmd of deps.catalog) {
      server.registerTool(cmd.name, { description: cmd.description, inputSchema: cmd.input }, async (args: unknown) => {
        const started = Date.now();
        try {
          const out = await cmd.run(deps.ctx, args);
          deps.logger.info("tool", { name: cmd.name, ms: Date.now() - started, ok: !(out instanceof PartialFailure) });
          if (out instanceof PartialFailure) return textResult(out.payload, true);
          return out instanceof WithImages ? imageResult(out) : textResult(out);
        } catch (e) {
          const error = toErrorPayload(e);
          deps.logger.info("tool", { name: cmd.name, ms: Date.now() - started, ok: false, code: error.code });
          return textResult({ error }, true);
        }
      });
    }
    return server;
  }

  async function handle(req: IncomingMessage, res: ServerResponse): Promise<void> {
    const sessionHeader = req.headers["mcp-session-id"];
    const sessionId = Array.isArray(sessionHeader) ? sessionHeader[0] : sessionHeader;
    const existing = sessionId ? transports.get(sessionId) : undefined;
    if (existing) {
      await existing.handleRequest(req, res);
      return;
    }
    if (sessionId) {
      res.writeHead(404, { "content-type": "application/json" });
      res.end(JSON.stringify({ jsonrpc: "2.0", error: { code: -32001, message: "Session not found" }, id: null }));
      return;
    }
    const transport: StreamableHTTPServerTransport = new StreamableHTTPServerTransport({
      sessionIdGenerator: () => randomUUID(),
      onsessioninitialized: (id) => {
        transports.set(id, transport);
      },
      onsessionclosed: (id) => {
        transports.delete(id);
      },
    });
    transport.onclose = () => {
      if (transport.sessionId) transports.delete(transport.sessionId);
    };
    await buildServer().connect(transport);
    await transport.handleRequest(req, res);
  }

  async function closeAll(): Promise<void> {
    await Promise.allSettled([...transports.values()].map((t) => t.close()));
    transports.clear();
  }

  return { handle, closeAll };
}
