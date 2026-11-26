import { randomBytes } from "node:crypto";
import { chmodSync, existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";

export const DEFAULT_PORT = 47823;

export interface Config {
  port: number;
  allowScripts: boolean;
  /** Add-in id written into the manifest; generated once by `setup`. */
  addinId: string;
  newDocTimeoutMs: number;
}

const DEFAULTS: Config = { port: DEFAULT_PORT, allowScripts: true, addinId: "", newDocTimeoutMs: 45_000 };

/** Office Bridge's own directory. Never the user's working folder. */
export function bridgeHome(): string {
  return process.env.OFFICE_BRIDGE_HOME ?? join(homedir(), ".office-bridge");
}

export function bridgePaths() {
  const home = bridgeHome();
  return {
    home,
    config: join(home, "config.json"),
    token: join(home, "token"),
    lock: join(home, "daemon.lock"),
    logs: join(home, "logs"),
    // Same name as in Word's wef folder on macOS, so a copy made with Finder needs no renaming.
    manifest: join(home, "office-bridge.xml"),
  };
}

export function ensureHome(): void {
  const { home, logs } = bridgePaths();
  mkdirSync(home, { recursive: true, mode: 0o700 });
  mkdirSync(logs, { recursive: true, mode: 0o700 });
}

export function loadConfig(): Config {
  const { config } = bridgePaths();
  if (!existsSync(config)) return { ...DEFAULTS };
  const raw = JSON.parse(readFileSync(config, "utf8")) as Partial<Config>;
  return { ...DEFAULTS, ...raw };
}

export function saveConfig(c: Config): void {
  ensureHome();
  writeFileSync(bridgePaths().config, `${JSON.stringify(c, null, 2)}\n`, { mode: 0o600 });
}

/** Shared secret between the shim and the daemon's /mcp endpoint. Readable only by the user. */
export function readOrCreateToken(): string {
  const { token } = bridgePaths();
  if (existsSync(token)) return readFileSync(token, "utf8").trim();
  ensureHome();
  const value = randomBytes(32).toString("hex");
  writeFileSync(token, value, { mode: 0o600 });
  try {
    chmodSync(token, 0o600);
  } catch {
    // Windows ignores POSIX modes; the file lives under the user's profile.
  }
  return value;
}
