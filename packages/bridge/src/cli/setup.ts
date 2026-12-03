import { execFileSync } from "node:child_process";
import { randomUUID } from "node:crypto";
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname } from "node:path";
import { bridgePaths, ensureHome, loadConfig, readOrCreateToken, saveConfig } from "../config.js";
import { ensureCertificates, isCaTrusted, leafExpiry, trustCa, untrustCa } from "../tls.js";
import { health, stopDaemon } from "./daemon-control.js";
import { renderManifest } from "./manifest.js";
import { MANIFEST_TEMPLATE, VERSION } from "./paths.js";
import { MAC_FILE, MAC_WORD_DOCUMENTS, SideloadBlocked, sideload, sideloadState, unsideload } from "./sideload.js";
import { parseApprovalMode, setupCodexApproval, type ApprovalMode } from "./codex-approval.js";

const print = (s: string) => console.log(s);
let say = print;

/** `say` receives each line of output: the console from the CLI, the tool result from the setup MCP server. */
export async function setup(args: string[], out: (line: string) => void = print, interactive = false): Promise<void> {
  say = out;
  try {
    await runSetup(args, interactive);
  } finally {
    say = print;
  }
}

export function parseSetupOptions(args: string[]): { port?: number; approval?: ApprovalMode } {
  const options: { port?: number; approval?: ApprovalMode } = {};
  for (let i = 0; i < args.length; i += 2) {
    if (args[i] === "--port" && options.port === undefined) {
      const value = args[i + 1] ?? "";
      const port = Number(value);
      if (!/^\d+$/.test(value) || !Number.isInteger(port) || port < 1025 || port > 65535) throw new Error("--port must be between 1025 and 65535");
      options.port = port;
    } else if (args[i] === "--codex-approval" && options.approval === undefined) {
      options.approval = parseApprovalMode(args[i + 1]);
    } else throw new Error(`Unknown or repeated setup option: ${args[i]}`);
  }
  return options;
}

async function runSetup(args: string[], interactive: boolean): Promise<void> {
  const { port, approval } = parseSetupOptions(args);
  await setupCodexApproval(approval, say, interactive);

  ensureHome();
  const config = loadConfig();
  if (!config.addinId) config.addinId = randomUUID();
  if (port !== undefined) config.port = port;
  saveConfig(config);
  readOrCreateToken();

  if (await stopDaemon()) say("• Stopped the running daemon (it restarts on the next agent session).");

  const { caCreated } = await ensureCertificates({ createCa: true });
  if (caCreated || !isCaTrusted()) {
    say("• Trusting the Office Bridge local certificate. Your system will ask you to confirm.");
    trustCa();
  }
  say("• Local HTTPS certificate ready.");

  const paths = bridgePaths();
  const xml = renderManifest(readFileSync(MANIFEST_TEMPLATE, "utf8"), {
    port: config.port,
    addinId: config.addinId,
    version: VERSION,
  });
  writeFileSync(paths.manifest, xml);
  try {
    say(`• Add-in ${sideload(paths.manifest, config.addinId)}.`);
  } catch (e) {
    if (!(e instanceof SideloadBlocked)) throw e;
    copyWithFinderSteps(paths.manifest);
    return;
  }

  say("");
  say("Done. Next:");
  say("  1. Quit Word completely and open it again.");
  say("  2. Open a document → Home tab → Office Bridge.");
  say("  3. In your agent, add the MCP server:  office-bridge mcp");
}

/** macOS kept this terminal out of Word's folder; Finder can copy the file there. */
function copyWithFinderSteps(manifestPath: string): void {
  const revealed = revealInFinder(manifestPath);
  say("• macOS didn't let this terminal into Word's folder: it protects each app's data.");
  say("  Copy the add-in file into Word with Finder instead:");
  say(
    revealed
      ? `    1. Finder now shows ${MAC_FILE}. Keep that window open.`
      : `    1. In Finder, press Cmd+Shift+G and go to ${dirname(manifestPath)}`,
  );
  say("    2. Open a second Finder window (Cmd+N), press Cmd+Shift+G and go to:");
  say(`         ${MAC_WORD_DOCUMENTS}`);
  say("    3. If there's no folder named wef there, create one: File → New Folder, name it wef.");
  say(`    4. Drag ${MAC_FILE} into wef.`);
  say("");
  say("  Or give your terminal app Full Disk Access (System Settings → Privacy & Security),");
  say("  reopen it and run office-bridge setup again.");
  say("");
  say("Then:");
  say("  1. Quit Word completely and open it again.");
  say("  2. Open a document → Home tab → Office Bridge.");
  say("  3. In your agent, add the MCP server:  office-bridge mcp");
}

function revealInFinder(path: string): boolean {
  try {
    execFileSync("open", ["-R", path], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
}

export async function status(): Promise<void> {
  const config = loadConfig();
  const h = await health(config.port);
  const expiry = leafExpiry();
  say(`daemon:       ${h ? `running on https://localhost:${config.port} (v${h.version}, ${h.documents} document(s) connected)` : "not running"}`);
  say(`certificate:  ${expiry ? `valid until ${expiry.toISOString().slice(0, 10)}` : "missing — run office-bridge setup"}`);
  say(`trusted:      ${isCaTrusted() ? "yes" : "no — run office-bridge setup"}`);
  const state = config.addinId ? sideloadState(config.addinId) : "missing";
  say(
    `add-in:       ${
      state === "installed"
        ? "installed in Word"
        : state === "missing"
          ? "not installed — run office-bridge setup"
          : `can't check: macOS keeps this terminal out of Word's folder (if you copied ${MAC_FILE} there with Finder, it's installed)`
    }`,
  );
  say(`config:       ${bridgePaths().config}`);
  await setupCodexApproval(undefined, say, false);
}

export async function uninstall(): Promise<void> {
  const config = loadConfig();
  await stopDaemon();
  const removal = config.addinId ? unsideload(config.addinId) : "done";
  untrustCa();
  rmSync(bridgePaths().home, { recursive: true, force: true });
  if (removal === "blocked") {
    say("Office Bridge removed: local certificate and ~/.office-bridge.");
    say(`macOS kept this terminal out of Word's folder. To remove the add-in, delete ${MAC_FILE} from`);
    say(`${MAC_WORD_DOCUMENTS}/wef with Finder (Cmd+Shift+G), then restart Word.`);
    return;
  }
  say("Office Bridge removed: add-in, local certificate and ~/.office-bridge. Restart Word.");
}
