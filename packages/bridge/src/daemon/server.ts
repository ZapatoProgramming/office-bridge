import { createReadStream, existsSync, statSync } from "node:fs";
import type { IncomingMessage, ServerResponse } from "node:http";
import { createServer } from "node:https";
import type { AddressInfo } from "node:net";
import { extname, join, resolve, sep } from "node:path";
import { createCatalog, DocumentRegistry, type CommandConfig } from "@office-bridge/core";
import { WebSocketServer } from "ws";
import { NodeAutoOpenMarker } from "../autoopen/node-marker.js";
import { createWordApp } from "../autoopen/word-app.js";
import { NodeFileAccess } from "../files.js";
import type { Logger } from "../logger.js";
import { bearerMatches, isAllowedHost, isAllowedOrigin } from "../security.js";
import { createAddinGateway } from "./addin-gateway.js";
import { createMcpHandler } from "./mcp.js";
import { createPageRenderer } from "./page-renderer.js";

export interface DaemonOptions {
  port: number;
  host?: string;
  tls: { key: string | Buffer; cert: string | Buffer };
  token: string;
  /** Built add-in files (taskpane.html, assets). */
  staticDir: string;
  config: CommandConfig;
  logger: Logger;
  version: string;
  /** Add-in id from setup; written into the auto-open marker. Empty before setup. */
  addinId: string;
  /**
   * Version of the add-in manifest setup installed in Word. The auto-open marker must name it:
   * Word doesn't open the panel for a reference to another version. Defaults to `version`.
   */
  addinVersion?: string | undefined;
}

export interface RunningDaemon {
  port: number;
  registry: DocumentRegistry;
  /** Resolves once the server has stopped (after close() or POST /shutdown). */
  closed: Promise<void>;
  close(): Promise<void>;
}

const CONTENT_TYPES: Record<string, string> = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".png": "image/png",
  ".svg": "image/svg+xml",
  ".json": "application/json",
  ".map": "application/json",
  ".xml": "application/xml",
};

export async function startDaemon(opts: DaemonOptions): Promise<RunningDaemon> {
  const registry = new DocumentRegistry();
  const staticRoot = resolve(opts.staticDir);
  const gateway = createAddinGateway(registry, opts.logger);
  const mcp = createMcpHandler({
    catalog: createCatalog(),
    ctx: {
      registry,
      files: new NodeFileAccess(),
      marker: new NodeAutoOpenMarker({ addinId: opts.addinId, version: opts.addinVersion ?? opts.version }),
      word: createWordApp(),
      renderer: createPageRenderer(),
      config: opts.config,
      log: (e, d) => opts.logger.info(e, d),
    },
    version: opts.version,
    logger: opts.logger,
  });
  let port = opts.port;
  let resolveClosed!: () => void;
  const closed = new Promise<void>((r) => {
    resolveClosed = r;
  });

  const server = createServer({ key: opts.tls.key, cert: opts.tls.cert }, (req, res) => {
    void route(req, res).catch((e) => {
      opts.logger.error("http.error", { url: req.url, error: String(e) });
      if (!res.headersSent) res.writeHead(500);
      res.end();
    });
  });

  async function route(req: IncomingMessage, res: ServerResponse): Promise<void> {
    if (!isAllowedHost(req.headers.host, port)) {
      res.writeHead(403).end();
      return;
    }
    const url = new URL(req.url ?? "/", `https://localhost:${port}`);

    if (url.pathname === "/health") {
      res.writeHead(200, { "content-type": "application/json", "cache-control": "no-store" });
      res.end(JSON.stringify({ name: "office-bridge", version: opts.version, documents: registry.list().length }));
      return;
    }
    if (url.pathname === "/mcp") {
      if (!bearerMatches(req.headers.authorization, opts.token)) {
        res.writeHead(401).end();
        return;
      }
      await mcp.handle(req, res);
      return;
    }
    if (url.pathname === "/shutdown") {
      if (req.method !== "POST" || !bearerMatches(req.headers.authorization, opts.token)) {
        res.writeHead(401).end();
        return;
      }
      res.writeHead(200).end();
      setImmediate(() => void close());
      return;
    }
    serveStatic(url.pathname, req, res);
  }

  function serveStatic(pathname: string, req: IncomingMessage, res: ServerResponse): void {
    if (req.method !== "GET" && req.method !== "HEAD") {
      res.writeHead(405).end();
      return;
    }
    let rel: string;
    try {
      rel = decodeURIComponent(pathname === "/" ? "/taskpane.html" : pathname);
    } catch {
      res.writeHead(400).end();
      return;
    }
    const file = resolve(join(staticRoot, rel));
    if (!file.startsWith(staticRoot + sep) || !existsSync(file) || !statSync(file).isFile()) {
      res.writeHead(404).end();
      return;
    }
    const type = CONTENT_TYPES[extname(file)] ?? "application/octet-stream";
    res.writeHead(200, {
      "content-type": type,
      "cache-control": type.startsWith("text/html") ? "no-store" : "no-cache",
      "x-content-type-options": "nosniff",
    });
    if (req.method === "HEAD") res.end();
    else createReadStream(file).pipe(res);
  }

  const wss = new WebSocketServer({ noServer: true, maxPayload: 64 * 1024 * 1024 });
  server.on("upgrade", (req, socket, head) => {
    const pathname = new URL(req.url ?? "/", "https://localhost").pathname;
    if (pathname !== "/addin" || !isAllowedHost(req.headers.host, port) || !isAllowedOrigin(req.headers.origin, port)) {
      opts.logger.info("addin.rejected", { origin: req.headers.origin, host: req.headers.host });
      socket.write("HTTP/1.1 403 Forbidden\r\nConnection: close\r\n\r\n");
      socket.destroy();
      return;
    }
    wss.handleUpgrade(req, socket, head, (ws) => gateway.accept(ws));
  });

  await new Promise<void>((resolveListen, reject) => {
    server.once("error", reject);
    server.listen(opts.port, opts.host ?? "127.0.0.1", () => {
      server.off("error", reject);
      resolveListen();
    });
  });
  port = (server.address() as AddressInfo).port;
  opts.logger.info("daemon.started", { port });

  let closing: Promise<void> | undefined;
  function close(): Promise<void> {
    closing ??= (async () => {
      gateway.closeAll();
      wss.close();
      await mcp.closeAll();
      const stopped = new Promise<void>((r) => server.close(() => r()));
      server.closeAllConnections();
      await stopped;
      opts.logger.info("daemon.stopped", {});
      resolveClosed();
    })();
    return closing;
  }

  return { port, registry, closed, close };
}
