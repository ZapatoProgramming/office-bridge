import { BridgeError } from "./errors.js";
import type { Capabilities } from "./protocol.js";

const WHAT: Record<keyof Capabilities, string> = {
  api16: "Word JavaScript API 1.6 (Microsoft 365)",
  pages: "page counting (Word desktop for Mac or Windows, recent Microsoft 365 build)",
  pdf: "PDF export (Word desktop for Mac or Windows)",
  hiddenDocument: "creating documents in a new window (Word desktop for Mac or Windows)",
  insertFile: "loading a base document (Word JavaScript API 1.5)",
  fontReset: "resetting character formatting (Word desktop, WordApiDesktop 1.3)",
  activate: "bringing a document's window to the front (Word desktop, WordApiDesktop 1.4)",
};

export function requireCapability(caps: Capabilities, cap: keyof Capabilities, platform: string): void {
  if (!caps[cap]) {
    throw new BridgeError("UNSUPPORTED", `This Word (${platform}) does not support ${WHAT[cap]}.`);
  }
}
