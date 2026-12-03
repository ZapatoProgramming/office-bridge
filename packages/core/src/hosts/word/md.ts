import type { Content, Run } from "./model.js";

export const CODE_FONT = "Consolas";

type Fmt = Omit<Run, "text">;

/**
 * Minimal inline Markdown → runs. Supports **bold**, *italic*, `code`, [text](url), $math$ (LaTeX, as an
 * inline equation) and backslash escapes. Anything that doesn't form a closed construct stays literal,
 * so no character is ever dropped. Math follows pandoc's rule so prices stay text: the opening $ needs
 * a non-space after it, the closing one a non-space before it and no digit after it ($5 and $10).
 */
export function parseInlineMd(md: string): Run[] {
  const out: Run[] = [];
  parseRange(md, 0, md.length, {}, out);
  return mergeRuns(out);
}

export function contentToRuns(c: Content): Run[] {
  if (c.runs !== undefined) return c.runs;
  if (c.md !== undefined) return parseInlineMd(c.md);
  if (c.text !== undefined) return c.text === "" ? [] : [{ text: c.text }];
  return [];
}

function parseRange(s: string, start: number, end: number, fmt: Fmt, out: Run[]): void {
  let buf = "";
  const flush = () => {
    if (buf) out.push({ text: buf, ...fmt });
    buf = "";
  };

  let i = start;
  while (i < end) {
    const c = s[i];

    if (c === "\\" && i + 1 < end) {
      buf += s[i + 1];
      i += 2;
      continue;
    }

    if (c === "$") {
      const close = mathClose(s, i, end);
      if (close !== -1) {
        flush();
        out.push({ text: s.slice(i + 1, close), math: true });
        i = close + 1;
        continue;
      }
      buf += c;
      i += 1;
      continue;
    }

    if (c === "`") {
      const close = indexOfUnescaped(s, "`", i + 1, end);
      if (close !== -1) {
        flush();
        if (close > i + 1) out.push({ text: s.slice(i + 1, close), ...fmt, font: CODE_FONT });
        i = close + 1;
        continue;
      }
      buf += c;
      i += 1;
      continue;
    }

    if (s.startsWith("**", i) && i + 1 < end) {
      const close = findClose(s, "**", i + 2, end);
      if (close !== -1) {
        flush();
        parseRange(s, i + 2, close, { ...fmt, bold: true }, out);
        i = close + 2;
        continue;
      }
      buf += "**";
      i += 2;
      continue;
    }

    if (c === "*") {
      const close = findClose(s, "*", i + 1, end);
      if (close !== -1 && close > i + 1) {
        flush();
        parseRange(s, i + 1, close, { ...fmt, italic: true }, out);
        i = close + 1;
        continue;
      }
      buf += c;
      i += 1;
      continue;
    }

    if (c === "[") {
      const link = matchLink(s, i, end);
      if (link) {
        flush();
        parseRange(s, i + 1, link.textEnd, { ...fmt, link: link.url }, out);
        i = link.end;
        continue;
      }
    }

    buf += c;
    i += 1;
  }
  flush();
}

/** Finds the closing marker, skipping escapes, code spans and (for "*") nested bold spans. */
function findClose(s: string, marker: "**" | "*", from: number, end: number): number {
  let j = from;
  while (j < end) {
    const c = s[j];
    if (c === "\\") {
      j += 2;
      continue;
    }
    if (c === "`") {
      const close = indexOfUnescaped(s, "`", j + 1, end);
      j = close === -1 ? j + 1 : close + 1;
      continue;
    }
    if (c === "$") {
      const close = mathClose(s, j, end);
      j = close === -1 ? j + 1 : close + 1;
      continue;
    }
    if (marker === "**") {
      if (s.startsWith("**", j) && j + 1 < end) return j;
      j += 1;
      continue;
    }
    if (s.startsWith("**", j) && j + 1 < end) {
      const inner = findClose(s, "**", j + 2, end);
      j = inner === -1 ? j + 2 : inner + 2;
      continue;
    }
    if (c === "*") return j;
    j += 1;
  }
  return -1;
}

/** Index of the $ closing an inline equation opened at `at`, or -1 when it isn't one. */
function mathClose(s: string, at: number, end: number): number {
  const first = s[at + 1];
  if (first === undefined || at + 1 >= end || /\s/.test(first) || first === "$") return -1;
  for (let j = at + 1; j < end; j++) {
    if (s[j] === "\\") {
      j++;
      continue;
    }
    if (s[j] === "$") {
      if (/\s/.test(s[j - 1]!) || /[0-9]/.test(s[j + 1] ?? "")) continue;
      return j;
    }
  }
  return -1;
}

function indexOfUnescaped(s: string, ch: string, from: number, end: number): number {
  for (let j = from; j < end; j++) {
    if (s[j] === "\\") {
      j++;
      continue;
    }
    if (s[j] === ch) return j;
  }
  return -1;
}

function matchLink(s: string, at: number, end: number): { textEnd: number; url: string; end: number } | null {
  const textEnd = indexOfUnescaped(s, "]", at + 1, end);
  if (textEnd === -1 || s[textEnd + 1] !== "(") return null;
  const urlEnd = s.indexOf(")", textEnd + 2);
  if (urlEnd === -1 || urlEnd >= end) return null;
  const url = s.slice(textEnd + 2, urlEnd).trim();
  if (!url) return null;
  return { textEnd, url, end: urlEnd + 1 };
}

function sameFormat(a: Run, b: Run): boolean {
  const keys = new Set([...Object.keys(a), ...Object.keys(b)]);
  keys.delete("text");
  for (const k of keys) {
    if ((a as Record<string, unknown>)[k] !== (b as Record<string, unknown>)[k]) return false;
  }
  return true;
}

export function mergeRuns(runs: Run[]): Run[] {
  const out: Run[] = [];
  for (const r of runs) {
    if (!r.text) continue;
    const last = out[out.length - 1];
    // Two equations side by side stay two equations.
    if (last && !r.math && sameFormat(last, r)) last.text += r.text;
    else out.push({ ...r });
  }
  return out;
}
