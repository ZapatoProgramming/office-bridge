import { descendantsNS } from "./xml-dom.js";

export const METADATA_NS = "urn:office-bridge:metadata:v1";

/**
 * Built as a string, not with document.implementation.createDocument: DOM implementations differ
 * on what that returns (happy-dom ignores the namespace and root name), and this is all we need.
 */
export function encodeMetadata(map: Record<string, string>): string {
  const entries = Object.entries(map)
    .map(([key, value]) => `<entry key="${escapeXml(key, ATTR)}">${escapeXml(value, TEXT)}</entry>`)
    .join("");
  return `<metadata xmlns="${METADATA_NS}">${entries}</metadata>`;
}

export function decodeMetadata(xml: string): Record<string, string> {
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  const out: Record<string, string> = {};
  for (const e of descendantsNS(doc, METADATA_NS, "entry")) {
    const key = e.getAttribute("key");
    if (key) out[key] = e.textContent ?? "";
  }
  return out;
}

// Text keeps tabs and newlines as they are. Attribute values would turn them into spaces, so
// they become character references there. A bare CR is normalized away by the parser in both.
const TEXT = /[&<>\r]/g;
const ATTR = /[&<>"\t\n\r]/g;
const REFS: Record<string, string> = {
  "&": "&amp;",
  "<": "&lt;",
  ">": "&gt;",
  '"': "&quot;",
  "\t": "&#9;",
  "\n": "&#10;",
  "\r": "&#13;",
};

function escapeXml(s: string, chars: RegExp): string {
  return s.replace(chars, (c) => REFS[c] ?? c);
}
