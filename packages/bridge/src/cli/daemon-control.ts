import { spawn } from "node:child_process";
import { existsSync, openSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { bridgePaths, ensureHome, loadConfig, readOrCreateToken } from "../config.js";
import { startDaemon } from "../daemon/server.js";
import { createLogger } from "../logger.js";
import { ensureCertificates, loadTls, trustedFetch } from "../tls.js";
import { ADDIN_STATIC_DIR, CLI_ENTRY, VERSION } from "./paths.js";

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

export interface Health {
  name: string;
  version: string;
  documents: number;
}

export async function health(port: number, timeoutMs = 1500): Promise<Health | undefined> {
  try {
    const res = await trustedFetch()(`https://localhost:${port}/health`, { signal: AbortSignal.timeout(timeoutMs) });
    if (!res.ok) return undefined;
    const body = (await res.json()) as Health;
    return body.name === "office-bridge" ? body : undefined;
  } catch {
    return undefined;
  }
}

/**
 * Starts the daemon in the background unless it already answers. A daemon from another version
 * (an updated plugin, or the CLI next to it) is restarted, so agents and the panel get this build.
 */
export async function ensureDaemon(): Promise<void> {
  const { port } = loadConfig();
  const running = await health(port);
  if (running?.version === VERSION) return;
  if (running) await stopDaemon();

  ensureHome();
  const out = openSync(join(bridgePaths().logs, "daemon.out"), "a");
  const child = spawn(process.execPath, [CLI_ENTRY, "run"], {
    detached: true,
    stdio: ["ignore", out, out],
    windowsHide: true,
  });
  child.unref();

  for (let i = 0; i < 50; i++) {
    await sleep(200);
    if (await health(port, 500)) return;
  }
  throw new Error(
    `The Office Bridge daemon did not start on port ${port}. See ${join(bridgePaths().logs, "daemon.out")}.`,
  );
}

export async function stopDaemon(): Promise<boolean> {
  const { port } = loadConfig();
  if (!(await health(port))) return false;
  await trustedFetch()(`https://localhost:${port}/shutdown`, {
    method: "POST",
    headers: { Authorization: `Bearer ${readOrCreateToken()}` },
  }).catch(() => undefined);
  for (let i = 0; i < 25; i++) {
    await sleep(200);
    if (!(await health(port, 300))) return true;
  }
  return false;
}

/** The daemon process itself (`office-bridge run`), in the foreground. */
export async function runDaemon(): Promise<void> {
  ensureHome();
  const config = loadConfig();
  const paths = bridgePaths();
  const logger = createLogger(join(paths.logs, "daemon.log"));
  await ensureCertificates({ createCa: false });
  const tls = loadTls();

  if (!existsSync(join(ADDIN_STATIC_DIR, "taskpane.html"))) {
    throw new Error(`Add-in files are missing in ${ADDIN_STATIC_DIR}. Run: npm run build`);
  }

  const daemon = await startDaemon({
    port: config.port,
    tls,
    token: readOrCreateToken(),
    staticDir: ADDIN_STATIC_DIR,
    config: { allowScripts: config.allowScripts, newDocTimeoutMs: config.newDocTimeoutMs },
    logger,
    version: VERSION,
    addinId: config.addinId,
  });
  writeFileSync(paths.lock, String(process.pid));

  const stop = () => void daemon.close();
  process.on("SIGINT", stop);
  process.on("SIGTERM", stop);
  await daemon.closed;
  if (existsSync(paths.lock) && readFileSync(paths.lock, "utf8") === String(process.pid)) rmSync(paths.lock);
  process.exit(0);
}
