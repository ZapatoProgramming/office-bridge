const ALPHABET = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
const LOOKUP = new Map<string, number>([...ALPHABET].map((c, i) => [c, i]));

/** Decodes base64 into a latin1 "binary string" (one char per byte). Isomorphic, no Buffer/atob. */
export function base64ToBinaryString(b64: string): string {
  const clean = b64.replace(/[^A-Za-z0-9+/]/g, "");
  let out = "";
  let buffer = 0;
  let bits = 0;
  for (const ch of clean) {
    buffer = ((buffer << 6) | (LOOKUP.get(ch) ?? 0)) & 0xffffff;
    bits += 6;
    if (bits >= 8) {
      bits -= 8;
      out += String.fromCharCode((buffer >> bits) & 0xff);
    }
  }
  return out;
}

/** Counts page objects in a PDF (fallback when the host can't count pages itself). */
export function countPdfPages(b64: string): number {
  const bin = base64ToBinaryString(b64);
  return (bin.match(/\/Type\s*\/Page(?![a-zA-Z])/g) ?? []).length;
}
