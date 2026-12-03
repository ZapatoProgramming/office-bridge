import { BridgeError } from "../../kernel/errors.js";
import { latexToOmml, normalizeOmml } from "./math.js";
import { contentToRuns } from "./md.js";
import { BUILT_IN_STYLE_RE, type Content, type Op, type StyleInfo, type WriteBlock } from "./model.js";

/**
 * Semantic checks a schema can't express. Runs before anything touches the document,
 * so a rejected batch leaves the document exactly as it was.
 */
export function validateBatch(ops: readonly Op[], styles: readonly StyleInfo[]): void {
  const known = new Map(styles.map((s) => [s.name.toLowerCase(), s.name]));

  const checkStyle = (style: string | undefined, op: number) => {
    if (style === undefined) return;
    if (known.has(style.toLowerCase()) || BUILT_IN_STYLE_RE.test(style)) return;
    throw new BridgeError("STYLE_NOT_FOUND", `Style "${style}" does not exist in this document (op ${op}).`, {
      details: { op, style, suggestions: suggest(style, styles) },
    });
  };

  /** Equations are converted up front, so a typo fails the batch before anything changes. */
  const checkMath = (op: number, latex: string) => {
    try {
      latexToOmml(latex);
    } catch (e) {
      const err = e as BridgeError;
      throw new BridgeError("INVALID_OP", `op ${op}: ${err.message}`, { hint: err.hint, details: { op, latex } });
    }
  };
  const checkContent = (c: Content, op: number) => {
    for (const r of contentToRuns(c)) if (r.math) checkMath(op, r.text);
  };

  const checkBlocks = (blocks: readonly WriteBlock[], op: number) => {
    for (const b of blocks) {
      if (b.type === "equation") {
        if (b.latex !== undefined) checkMath(op, b.latex);
        else {
          try {
            normalizeOmml(b.omml!);
          } catch (e) {
            throw new BridgeError("INVALID_OP", `op ${op}: ${(e as Error).message}`, { details: { op } });
          }
        }
        continue;
      }
      if (b.type === "table") b.rows.forEach((row) => row.forEach((cell) => checkContent(cell, op)));
      else if ("text" in b || "runs" in b || "md" in b) checkContent(b as Content, op);
      if ("style" in b) checkStyle(b.style, op);
      const runsList =
        b.type === "table"
          ? b.rows.flatMap((row) => row.flatMap((cell) => cell.runs ?? []))
          : "runs" in b
            ? (b.runs ?? [])
            : [];
      for (const r of runsList) checkStyle(r.char_style, op);
    }
  };

  const invalid = (op: number, message: string): never => {
    throw new BridgeError("INVALID_OP", `op ${op}: ${message}`, { details: { op } });
  };

  ops.forEach((o, i) => {
    switch (o.op) {
      case "insert": {
        const relative = o.position === "before" || o.position === "after";
        if (relative && !o.anchor) invalid(i, `position "${o.position}" needs an anchor block id.`);
        if (!relative && o.anchor) invalid(i, `position "${o.position}" takes no anchor; use container instead.`);
        if (relative && o.container) invalid(i, "container is only valid with position start or end.");
        checkBlocks(o.blocks, i);
        break;
      }
      case "copy":
      case "move": {
        const byIds = o.ids !== undefined;
        const byRange = o.from !== undefined || o.to !== undefined;
        if (byIds === byRange) invalid(i, `${o.op} takes either ids or a from/to range.`);
        if (byRange && (o.from === undefined || o.to === undefined)) invalid(i, `a ${o.op} range needs both from and to.`);
        const relative = o.position === "before" || o.position === "after";
        if (relative && !o.anchor) invalid(i, `position "${o.position}" needs an anchor block id.`);
        if (!relative && o.anchor) invalid(i, `position "${o.position}" takes no anchor; use container instead.`);
        if (relative && o.container) invalid(i, "container is only valid with position start or end.");
        const moved = new Set(o.ids ?? [o.from!, o.to!]);
        if (o.op === "move" && o.anchor && moved.has(o.anchor)) invalid(i, "a block can't be moved next to itself.");
        break;
      }
      case "update": {
        const changes = [o.style, o.align, o.text, o.runs, o.md].some((v) => v !== undefined);
        if (!changes) invalid(i, "update needs at least one of style, align, text, runs or md.");
        checkStyle(o.style, i);
        for (const r of o.runs ?? []) checkStyle(r.char_style, i);
        checkContent(o, i);
        break;
      }
      case "update_table": {
        if (!o.id.startsWith("t")) invalid(i, `update_table needs a table id (t<n>), got ${o.id}; use update for paragraphs.`);
        const seen = new Set<string>();
        for (const c of o.cells ?? []) {
          const key = `${c.row},${c.col}`;
          if (seen.has(key)) invalid(i, `cell ${key} appears twice.`);
          seen.add(key);
        }
        const cells = [...(o.rows ?? []).flat(), ...(o.cells ?? [])];
        for (const c of cells) for (const r of c.runs ?? []) checkStyle(r.char_style, i);
        for (const c of cells) checkContent(c, i);
        break;
      }
      case "replace":
        checkBlocks(o.blocks, i);
        break;
      case "delete": {
        const byIds = o.ids !== undefined;
        const byRange = o.from !== undefined || o.to !== undefined;
        if (byIds === byRange) invalid(i, "delete takes either ids or a from/to range.");
        if (byRange && (o.from === undefined || o.to === undefined)) invalid(i, "a delete range needs both from and to.");
        break;
      }
      case "find_replace":
        if (o.scope && o.container) invalid(i, "use scope or container, not both.");
        break;
    }
  });
}

function suggest(style: string, styles: readonly StyleInfo[]): string[] {
  const q = style.toLowerCase();
  return styles
    .map((s) => ({ name: s.name, d: distance(q, s.name.toLowerCase()) }))
    .filter(({ name, d }) => d <= 3 || name.toLowerCase().includes(q) || q.includes(name.toLowerCase()))
    .sort((a, b) => a.d - b.d)
    .slice(0, 5)
    .map((s) => s.name);
}

function distance(a: string, b: string): number {
  const prev = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    let diag = prev[0]!;
    prev[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const tmp = prev[j]!;
      prev[j] = Math.min(prev[j]! + 1, prev[j - 1]! + 1, diag + (a[i - 1] === b[j - 1] ? 0 : 1));
      diag = tmp;
    }
  }
  return prev[b.length]!;
}
