import { appendFileSync, mkdirSync } from "node:fs";
import { dirname } from "node:path";

export interface Logger {
  info(event: string, data?: Record<string, unknown>): void;
  error(event: string, data?: Record<string, unknown>): void;
}

/** JSON-lines log under ~/.office-bridge/logs. Never throws: logging must not break a tool call. */
export function createLogger(file: string): Logger {
  try {
    mkdirSync(dirname(file), { recursive: true });
  } catch {
    // ignore
  }
  const write = (level: string, event: string, data?: Record<string, unknown>) => {
    try {
      appendFileSync(file, `${JSON.stringify({ ts: new Date().toISOString(), level, event, ...data })}\n`);
    } catch {
      // ignore
    }
  };
  return {
    info: (event, data) => write("info", event, data),
    error: (event, data) => write("error", event, data),
  };
}

export const silentLogger: Logger = { info: () => {}, error: () => {} };
