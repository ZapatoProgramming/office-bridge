import { ADDIN_HELLO, ADDIN_WELCOME, PROTOCOL_VERSION, RpcPeer, serveDocumentHost, type DocumentHost, type Hello } from "@office-bridge/core";
import { detectCapabilities } from "./capabilities.js";
import { createWordHost } from "./host.js";
import { connect } from "./transport.js";
import { createUi, type PanelUi } from "./ui.js";
import { documentTitle, documentUrl } from "./word/info.js";
import { createState } from "./word/state.js";
import { startTracking } from "./word/tracking.js";

const VERSION = "0.1.0";
const SESSION_KEY = "office-bridge.sessionKey";

const LABELS: Partial<Record<keyof DocumentHost, string>> = {
  read: "Read",
  apply: "Edited",
  revert: "Undid a batch",
  exportPdf: "Exported PDF",
  setMetadata: "Saved agent notes",
  runScript: "Ran a script",
  createDocument: "Opened a new document",
  loadBase: "Loaded a base document",
  save: "Saved",
};

/** Shows each agent call in the panel, so the user sees what is happening. */
function withActivity(host: DocumentHost, ui: PanelUi): DocumentHost {
  const wrapped = { ...host };
  for (const key of Object.keys(LABELS) as Array<keyof DocumentHost>) {
    const fn = host[key] as (...args: unknown[]) => Promise<unknown>;
    (wrapped as Record<string, unknown>)[key] = async (...args: unknown[]) => {
      try {
        const out = await fn(...args);
        ui.activity(LABELS[key]!, true);
        return out;
      } catch (e) {
        ui.activity(`${LABELS[key]} — failed`, false);
        throw e;
      }
    };
  }
  return wrapped;
}

function sessionKey(): string {
  const existing = sessionStorage.getItem(SESSION_KEY);
  if (existing) return existing;
  const key = crypto.randomUUID();
  sessionStorage.setItem(SESSION_KEY, key);
  return key;
}

Office.onReady(async (info) => {
  const ui = createUi();
  if (info.host !== Office.HostType.Word) {
    ui.status("unsupported", "Office Bridge works in Word.");
    return;
  }
  const caps = detectCapabilities((name, version) => Office.context.requirements.isSetSupported(name, version));
  if (!caps.api16) {
    ui.status("unsupported", "Needs Word for Microsoft 365 (Word JavaScript API 1.6).");
    return;
  }

  const state = createState(caps);
  await startTracking(state).catch(() => undefined);
  const host = withActivity(createWordHost(state), ui);
  const key = sessionKey();

  connect(
    `wss://${location.host}/addin`,
    (channel) => {
      const peer = new RpcPeer(channel);
      serveDocumentHost(peer, host);
      peer.onNotification(ADDIN_WELCOME, (p) => {
        const { id } = p as { id: string };
        ui.docId(id);
        ui.status("connected", "Connected. Your agent can edit this document.");
      });
      const hello: Hello = {
        protocol: PROTOCOL_VERSION,
        app: "word",
        addinVersion: VERSION,
        platform: String(Office.context.platform),
        url: documentUrl(),
        title: documentTitle(),
        sessionKey: key,
        capabilities: caps,
      };
      peer.notify(ADDIN_HELLO, hello);
    },
    (s) => {
      if (s === "connecting") ui.status("connecting", "Connecting to Office Bridge…");
      if (s === "closed") ui.status("offline", "Office Bridge isn't running. Start your agent or run: office-bridge start");
    },
  );
});
