import { execFileSync } from "node:child_process";
import { X509Certificate } from "node:crypto";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";
import { generate } from "selfsigned";
import { Agent, fetch as undiciFetch } from "undici";
import { bridgeHome } from "./config.js";

export const CA_NAME = "Office Bridge Local CA";
const DAY = 86_400_000;
/** Apple rejects user-trusted TLS leaf certificates valid for more than 825 days; stay well under. */
const LEAF_DAYS = 397;
const CA_YEARS = 10;
const RENEW_WITHIN_DAYS = 30;

export function certPaths() {
  const dir = join(bridgeHome(), "certs");
  return {
    dir,
    caKey: join(dir, "ca.key"),
    caCert: join(dir, "ca.crt"),
    key: join(dir, "localhost.key"),
    cert: join(dir, "localhost.crt"),
  };
}

/** Creates the local CA (once) and a localhost certificate signed by it, renewing the latter before it expires. */
export async function ensureCertificates(opts: { createCa: boolean }): Promise<{ caCreated: boolean; leafRenewed: boolean }> {
  const p = certPaths();
  mkdirSync(p.dir, { recursive: true, mode: 0o700 });
  let caCreated = false;

  if (!existsSync(p.caKey) || !existsSync(p.caCert)) {
    if (!opts.createCa) throw new Error("Office Bridge certificates are missing. Run: office-bridge setup");
    const now = new Date();
    const ca = await generate([{ name: "commonName", value: CA_NAME }], {
      algorithm: "sha256",
      keySize: 2048,
      notBeforeDate: now,
      notAfterDate: new Date(now.getTime() + CA_YEARS * 365 * DAY),
      extensions: [
        { name: "basicConstraints", cA: true, critical: true },
        { name: "keyUsage", keyCertSign: true, cRLSign: true, digitalSignature: true, critical: true },
      ],
    });
    writeFileSync(p.caKey, ca.private, { mode: 0o600 });
    writeFileSync(p.caCert, ca.cert);
    caCreated = true;
  }

  const needsLeaf =
    caCreated ||
    !existsSync(p.key) ||
    !existsSync(p.cert) ||
    new Date(new X509Certificate(readFileSync(p.cert)).validTo).getTime() - Date.now() < RENEW_WITHIN_DAYS * DAY;

  if (needsLeaf) {
    const now = new Date();
    const leaf = await generate([{ name: "commonName", value: "localhost" }], {
      algorithm: "sha256",
      keySize: 2048,
      notBeforeDate: now,
      notAfterDate: new Date(now.getTime() + LEAF_DAYS * DAY),
      ca: { key: readFileSync(p.caKey, "utf8"), cert: readFileSync(p.caCert, "utf8") },
      extensions: [
        { name: "basicConstraints", cA: false },
        { name: "keyUsage", digitalSignature: true, keyEncipherment: true, critical: true },
        { name: "extKeyUsage", serverAuth: true },
        {
          name: "subjectAltName",
          altNames: [
            { type: 2, value: "localhost" },
            { type: 7, ip: "127.0.0.1" },
          ],
        },
      ],
    });
    writeFileSync(p.key, leaf.private, { mode: 0o600 });
    writeFileSync(p.cert, leaf.cert);
  }
  return { caCreated, leafRenewed: needsLeaf };
}

export function loadTls(): { key: Buffer; cert: Buffer; ca: Buffer } {
  const p = certPaths();
  if (!existsSync(p.key) || !existsSync(p.cert) || !existsSync(p.caCert)) {
    throw new Error("Office Bridge certificates are missing. Run: office-bridge setup");
  }
  return { key: readFileSync(p.key), cert: readFileSync(p.cert), ca: readFileSync(p.caCert) };
}

export function leafExpiry(): Date | undefined {
  const { cert } = certPaths();
  return existsSync(cert) ? new Date(new X509Certificate(readFileSync(cert)).validTo) : undefined;
}

const loginKeychain = () => join(homedir(), "Library", "Keychains", "login.keychain-db");

function quietly(cmd: string, args: string[]): void {
  try {
    execFileSync(cmd, args, { stdio: ["ignore", "pipe", "pipe"] });
  } catch (e) {
    const detail = ((e as { stderr?: Buffer }).stderr?.toString() || (e as { stdout?: Buffer }).stdout?.toString() || "").trim();
    throw new Error(`Could not trust the Office Bridge certificate (${cmd}${detail ? `: ${detail}` : ""}). Run setup again and confirm.`);
  }
}

/**
 * Adds the local CA to the current user's trust store. The OS asks the user to confirm in a dialog.
 * Output is captured, not inherited: setup also runs inside the MCP server, where stdout is the protocol.
 */
export function trustCa(): void {
  const { caCert } = certPaths();
  if (process.platform === "darwin") {
    quietly("security", ["add-trusted-cert", "-r", "trustRoot", "-k", loginKeychain(), caCert]);
  } else if (process.platform === "win32") {
    quietly("certutil", ["-user", "-addstore", "-f", "Root", caCert]);
  } else {
    throw new Error(`Trust ${caCert} as a root certificate in your system and browser, then re-run setup.`);
  }
}

export function isCaTrusted(): boolean {
  const { caCert } = certPaths();
  if (!existsSync(caCert)) return false;
  try {
    if (process.platform === "darwin") {
      execFileSync("security", ["verify-cert", "-c", caCert, "-k", loginKeychain()], { stdio: "ignore" });
      return true;
    }
    if (process.platform === "win32") {
      execFileSync("certutil", ["-user", "-verifystore", "Root", CA_NAME], { stdio: "ignore" });
      return true;
    }
  } catch {
    return false;
  }
  return false;
}

export function untrustCa(): void {
  try {
    if (process.platform === "darwin") {
      execFileSync("security", ["delete-certificate", "-c", CA_NAME, loginKeychain()], { stdio: "ignore" });
    } else if (process.platform === "win32") {
      execFileSync("certutil", ["-user", "-delstore", "Root", CA_NAME], { stdio: "ignore" });
    }
  } catch {
    // already gone
  }
}

let cachedFetch: typeof fetch | undefined;

/** fetch that trusts exactly our local CA (Node doesn't read the system trust store by default). */
export function trustedFetch(): typeof fetch {
  if (cachedFetch) return cachedFetch;
  const agent = new Agent({ connect: { ca: readFileSync(certPaths().caCert) } });
  cachedFetch = ((url: string | URL, init?: RequestInit) =>
    undiciFetch(url, { ...(init as object), dispatcher: agent } as Parameters<typeof undiciFetch>[1])) as unknown as typeof fetch;
  return cachedFetch;
}
