import { BridgeError } from "../../kernel/errors.js";

/**
 * LaTeX (the common subset agents write) → Office Math Markup, the equation format Word stores.
 * Pure string building, so it can run in the daemon (to validate a batch up front) and in the add-in.
 * The reverse direction lives in the add-in, which has a DOM to read OMML with.
 */

export const M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";
export const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

/* ───────────── Symbols ───────────── */

const GREEK: Record<string, string> = {
  alpha: "α", beta: "β", gamma: "γ", delta: "δ", epsilon: "ϵ", varepsilon: "ε", zeta: "ζ", eta: "η",
  theta: "θ", vartheta: "ϑ", iota: "ι", kappa: "κ", lambda: "λ", mu: "μ", nu: "ν", xi: "ξ", omicron: "ο",
  pi: "π", varpi: "ϖ", rho: "ρ", varrho: "ϱ", sigma: "σ", varsigma: "ς", tau: "τ", upsilon: "υ",
  phi: "ϕ", varphi: "φ", chi: "χ", psi: "ψ", omega: "ω",
  Gamma: "Γ", Delta: "Δ", Theta: "Θ", Lambda: "Λ", Xi: "Ξ", Pi: "Π", Sigma: "Σ", Upsilon: "Υ",
  Phi: "Φ", Psi: "Ψ", Omega: "Ω",
};

export const SYMBOLS: Record<string, string> = {
  ...GREEK,
  cdot: "·", times: "×", div: "÷", pm: "±", mp: "∓", ast: "∗", star: "⋆", circ: "∘", bullet: "•",
  oplus: "⊕", otimes: "⊗", odot: "⊙", setminus: "∖", wedge: "∧", land: "∧", vee: "∨", lor: "∨",
  neg: "¬", lnot: "¬", cap: "∩", cup: "∪", sqcup: "⊔",
  leq: "≤", le: "≤", geq: "≥", ge: "≥", neq: "≠", ne: "≠", approx: "≈", equiv: "≡", sim: "∼",
  simeq: "≃", cong: "≅", propto: "∝", ll: "≪", gg: "≫", prec: "≺", succ: "≻", preceq: "⪯", succeq: "⪰",
  in: "∈", notin: "∉", ni: "∋", subset: "⊂", supset: "⊃", subseteq: "⊆", supseteq: "⊇",
  mid: "∣", nmid: "∤", parallel: "∥", perp: "⊥", models: "⊨", vdash: "⊢",
  to: "→", rightarrow: "→", leftarrow: "←", gets: "←", leftrightarrow: "↔", Rightarrow: "⇒",
  Leftarrow: "⇐", Leftrightarrow: "⇔", implies: "⟹", iff: "⟺", mapsto: "↦", uparrow: "↑",
  downarrow: "↓", longrightarrow: "⟶", longleftarrow: "⟵",
  infty: "∞", partial: "∂", nabla: "∇", forall: "∀", exists: "∃", nexists: "∄", emptyset: "∅",
  varnothing: "∅", aleph: "ℵ", hbar: "ℏ", ell: "ℓ", Re: "ℜ", Im: "ℑ", wp: "℘", angle: "∠",
  triangle: "△", degree: "°", prime: "′", top: "⊤", bot: "⊥", therefore: "∴", because: "∵",
  ldots: "…", dots: "…", cdots: "⋯", vdots: "⋮", ddots: "⋱",
  langle: "⟨", rangle: "⟩", lfloor: "⌊", rfloor: "⌋", lceil: "⌈", rceil: "⌉", vert: "|", Vert: "‖",
  lvert: "|", rvert: "|", lVert: "‖", rVert: "‖", lbrace: "{", rbrace: "}", backslash: "∖",
  colon: ":", percent: "%",
};

/** Spacing commands → spaces Word keeps inside an equation. */
const SPACES: Record<string, string> = { ",": " ", ":": " ", ";": " ", " ": " ", quad: " ", qquad: "  ", "!": "" };

/** \{ \} \% … : the character itself. */
const ESCAPED = new Set(["{", "}", "%", "$", "&", "#", "_", "|"]);

export const NARY: Record<string, { chr: string; integral: boolean }> = {
  sum: { chr: "∑", integral: false },
  prod: { chr: "∏", integral: false },
  coprod: { chr: "∐", integral: false },
  int: { chr: "∫", integral: true },
  iint: { chr: "∬", integral: true },
  iiint: { chr: "∭", integral: true },
  oint: { chr: "∮", integral: true },
  bigcup: { chr: "⋃", integral: false },
  bigcap: { chr: "⋂", integral: false },
  bigoplus: { chr: "⨁", integral: false },
  bigotimes: { chr: "⨂", integral: false },
  bigvee: { chr: "⋁", integral: false },
  bigwedge: { chr: "⋀", integral: false },
};

export const FUNCTIONS = new Set([
  "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh", "coth",
  "log", "ln", "lg", "exp", "det", "dim", "ker", "deg", "gcd", "arg", "hom", "Pr",
  "lim", "limsup", "liminf", "max", "min", "sup", "inf", "argmax", "argmin",
]);
/** Functions whose subscript goes underneath (\lim_{n\to\infty}). */
const LIMIT_FUNCTIONS = new Set(["lim", "limsup", "liminf", "max", "min", "sup", "inf", "argmax", "argmin"]);

export const ACCENTS: Record<string, string> = {
  hat: "̂", widehat: "̂", tilde: "̃", widetilde: "̃", dot: "̇", ddot: "̈",
  vec: "⃗", check: "̌", breve: "̆", acute: "́", grave: "̀",
};

const FONTS: Record<string, Partial<Pick<Run, "sty" | "scr">>> = {
  mathrm: { sty: "p" },
  mathbf: { sty: "b" },
  mathit: { sty: "i" },
  boldsymbol: { sty: "bi" },
  mathbb: { scr: "double-struck", sty: "p" },
  mathcal: { scr: "script", sty: "p" },
  mathscr: { scr: "script", sty: "p" },
  mathfrak: { scr: "fraktur", sty: "p" },
  mathsf: { scr: "sans-serif", sty: "p" },
  mathtt: { scr: "monospace", sty: "p" },
};

const MATRIX_DELIMS: Record<string, [string, string]> = {
  matrix: ["", ""],
  pmatrix: ["(", ")"],
  bmatrix: ["[", "]"],
  Bmatrix: ["{", "}"],
  vmatrix: ["|", "|"],
  Vmatrix: ["‖", "‖"],
  smallmatrix: ["", ""],
};

/** Ends the operand of a sum or integral: the next term starts after one of these. */
const TERM_BREAK = new Set(["+", "-", "−", "=", "<", ">", "≤", "≥", "≠", "≈", "≡", ",", ";", "→", "±", "∓", "∼", "∝"]);

/* ───────────── AST ───────────── */

interface Run {
  t: "run";
  text: string;
  sty?: "p" | "b" | "i" | "bi";
  scr?: string;
  /** Plain text (\text{…}), in the document font. */
  nor?: boolean;
}

type Node =
  | Run
  | { t: "f"; num: Node[]; den: Node[]; noBar?: boolean }
  | { t: "script"; base: Node[]; sub?: Node[]; sup?: Node[] }
  | { t: "pre"; sub: Node[]; sup: Node[]; base: Node[] }
  | { t: "rad"; deg?: Node[]; e: Node[] }
  | { t: "nary"; chr: string; integral: boolean; sub?: Node[]; sup?: Node[]; e: Node[] }
  | { t: "d"; beg: string; end: string; e: Node[] }
  | { t: "func"; name: Node[]; e: Node[] }
  | { t: "lim"; low: boolean; e: Node[]; lim: Node[] }
  | { t: "acc"; chr: string; e: Node[] }
  | { t: "bar"; top: boolean; e: Node[] }
  | { t: "group"; chr: string; top: boolean; e: Node[] }
  | { t: "box"; e: Node[] }
  | { t: "m"; rows: Node[][][] }
  | { t: "eqArr"; rows: Node[][] };

/* ───────────── Tokenizer ───────────── */

type Tok = (
  | { k: "cmd"; v: string }
  | { k: "char"; v: string }
  | { k: "num"; v: string }
  | { k: "open" }
  | { k: "close" }
  | { k: "sub" }
  | { k: "sup" }
  | { k: "amp" }
  | { k: "newline" }
) & { at?: number; end?: number };

function tokenize(chars: string[]): Tok[] {
  const out: Tok[] = [];
  let i = 0;
  const push = (t: Tok, from: number, to: number) => {
    t.at = from;
    t.end = to;
    out.push(t);
  };
  while (i < chars.length) {
    const c = chars[i]!;
    if (c === "\\") {
      const next = chars[i + 1];
      if (next === undefined) throw invalid("a lone backslash at the end");
      if (/[A-Za-z]/.test(next)) {
        let j = i + 1;
        let name = "";
        while (j < chars.length && /[A-Za-z]/.test(chars[j]!)) name += chars[j++];
        push({ k: "cmd", v: name }, i, j);
        i = j;
        continue;
      }
      if (next === "\\") push({ k: "newline" }, i, i + 2);
      else push({ k: "cmd", v: next }, i, i + 2);
      i += 2;
      continue;
    }
    if (/\s/.test(c)) {
      i++;
      continue;
    }
    if (/[0-9]/.test(c)) {
      let j = i;
      let v = "";
      while (j < chars.length && /[0-9.]/.test(chars[j]!)) v += chars[j++];
      if (v.endsWith(".")) {
        v = v.slice(0, -1);
        j--;
      }
      push({ k: "num", v }, i, j);
      i = j;
      continue;
    }
    const one = (t: Tok) => push(t, i, i + 1);
    if (c === "{") one({ k: "open" });
    else if (c === "}") one({ k: "close" });
    else if (c === "_") one({ k: "sub" });
    else if (c === "^") one({ k: "sup" });
    else if (c === "&") one({ k: "amp" });
    else if (c === "'") one({ k: "char", v: "′" });
    else if (c === "-") one({ k: "char", v: "−" });
    else if (c === "*") one({ k: "char", v: "∗" });
    else one({ k: "char", v: c });
    i++;
  }
  return out;
}

function invalid(what: string): BridgeError {
  return new BridgeError("INVALID_OP", `Can't read the equation: ${what}.`, {
    hint: "Use standard LaTeX math (\\frac, ^, _, \\sqrt, \\sum, \\left( \\right), \\begin{pmatrix}…), or pass omml.",
  });
}

/* ───────────── Parser ───────────── */

type Stop = "close" | "right" | "end" | "amp" | "newline" | "rbracket" | "eof";

class Parser {
  private i = 0;
  constructor(
    private readonly toks: Tok[],
    private readonly chars: string[],
  ) {}

  parseAll(): Node[] {
    const seq = this.seq(new Set<Stop>(["eof"]));
    if (this.i < this.toks.length) throw invalid(`unexpected "${show(this.toks[this.i]!)}"`);
    return seq;
  }

  private peek(): Tok | undefined {
    return this.toks[this.i];
  }

  private atStop(stops: Set<Stop>): boolean {
    const t = this.peek();
    if (!t) return true;
    if (t.k === "close") {
      if (!stops.has("close")) throw invalid('an unmatched "}"');
      return true;
    }
    if (t.k === "amp") return stops.has("amp");
    if (t.k === "newline") return stops.has("newline");
    if (t.k === "cmd" && t.v === "right") return stops.has("right");
    if (t.k === "cmd" && t.v === "end") return stops.has("end");
    if (t.k === "char" && t.v === "]" && stops.has("rbracket")) return true;
    return false;
  }

  /** A sequence of atoms (each with its scripts) up to a stop token, which is left unconsumed. */
  seq(stops: Set<Stop>): Node[] {
    const out: Node[] = [];
    while (!this.atStop(stops)) {
      const atom = this.atomWithScripts(stops);
      if (atom) out.push(...atom);
    }
    return out;
  }

  /** One atom and any _ / ^ after it. Returns undefined for things that produce nothing (\limits). */
  private atomWithScripts(stops: Set<Stop>): Node[] | undefined {
    const t = this.peek()!;
    if (t.k === "sub" || t.k === "sup") {
      // A script with nothing before it: attach to an empty base.
      return [this.scripts([], stops)];
    }
    const atom = this.atom(stops);
    if (atom === undefined) return undefined;
    if (atom.length === 1 && (atom[0]!.t === "nary" || atom[0]!.t === "func")) return atom;
    const next = this.peek();
    if (next && (next.k === "sub" || next.k === "sup")) return [this.scripts(atom, stops)];
    return atom;
  }

  private scripts(base: Node[], stops: Set<Stop>): Node {
    let sub: Node[] | undefined;
    let sup: Node[] | undefined;
    for (;;) {
      const t = this.peek();
      if (t?.k === "sub" && sub === undefined) {
        this.i++;
        sub = this.argument(stops);
      } else if (t?.k === "sup" && sup === undefined) {
        this.i++;
        sup = this.argument(stops);
      } else break;
    }
    const node: Node = { t: "script", base };
    if (sub) node.sub = sub;
    if (sup) node.sup = sup;
    return node;
  }

  /** The argument of a command or script: a {group} or a single atom. */
  private argument(stops: Set<Stop>): Node[] {
    const t = this.peek();
    if (!t) throw invalid("an argument is missing at the end");
    if (t.k === "open") return this.group();
    if (t.k === "close" || t.k === "amp" || t.k === "newline") throw invalid("an argument is missing");
    const a = this.atom(stops);
    return a ?? [];
  }

  private group(): Node[] {
    this.expect("open");
    const inner = this.seq(new Set<Stop>(["close"]));
    this.expect("close");
    return inner;
  }

  private expect(k: Tok["k"]): void {
    const t = this.peek();
    if (!t || t.k !== k) throw invalid(k === "close" ? 'a "{" is never closed' : `expected ${k}`);
    this.i++;
  }

  /** Raw text of a {group}, as written, for \text{…}, \operatorname{…} and environment names. */
  private rawGroup(): string {
    const open = this.peek();
    if (!open || open.k !== "open") throw invalid("\\text and \\begin need {…}");
    this.i++;
    let depth = 1;
    while (this.i < this.toks.length) {
      const x = this.toks[this.i++]!;
      if (x.k === "open") depth++;
      if (x.k === "close" && --depth === 0) return this.chars.slice(open.end, x.at).join("");
    }
    throw invalid('a "{" is never closed');
  }

  private atom(stops: Set<Stop>): Node[] | undefined {
    const t = this.toks[this.i++]!;
    switch (t.k) {
      case "num":
        return [{ t: "run", text: t.v }];
      case "open": {
        this.i--;
        return this.group();
      }
      case "char":
        return this.charAtom(t.v, stops);
      case "cmd":
        return this.command(t.v, stops);
      default:
        throw invalid(`unexpected "${show(t)}"`);
    }
  }

  /** ( … ) and [ … ] become growing delimiters when they match; anything else is a plain character. */
  private charAtom(c: string, stops: Set<Stop>): Node[] {
    const close = c === "(" ? ")" : c === "[" ? "]" : undefined;
    if (close && this.matchingIndex(c, close) !== -1) {
      const inner: Node[] = [];
      while (!(this.peek()?.k === "char" && (this.peek() as { v: string }).v === close)) {
        if (this.atStop(stops)) throw invalid(`"${c}" is never closed`);
        const a = this.atomWithScripts(stops);
        if (a) inner.push(...a);
      }
      this.i++;
      return [{ t: "d", beg: c, end: close, e: inner }];
    }
    return [{ t: "run", text: c }];
  }

  /** Index of the token closing `open` at this level, or -1 when it never closes here. */
  private matchingIndex(open: string, close: string): number {
    let depth = 0;
    let braces = 0;
    for (let j = this.i; j < this.toks.length; j++) {
      const x = this.toks[j]!;
      if (x.k === "open") braces++;
      else if (x.k === "close") {
        if (braces === 0) return -1;
        braces--;
      } else if (braces === 0 && x.k === "char") {
        if (x.v === open) depth++;
        else if (x.v === close) {
          if (depth === 0) return j;
          depth--;
        }
      } else if (braces === 0 && (x.k === "amp" || x.k === "newline" || (x.k === "cmd" && (x.v === "right" || x.v === "end")))) {
        return -1;
      }
    }
    return -1;
  }

  private command(name: string, stops: Set<Stop>): Node[] | undefined {
    if (name in SPACES) return SPACES[name] ? [{ t: "run", text: SPACES[name]! }] : undefined;
    if (ESCAPED.has(name)) return [{ t: "run", text: name }];
    if (name === "limits" || name === "nolimits" || name === "displaystyle" || name === "textstyle") return undefined;
    if (name === "left") return [this.leftRight()];
    if (name === "begin") return [this.environment()];
    if (name in NARY) return [this.nary(name, stops)];
    if (FUNCTIONS.has(name)) return [this.func([{ t: "run", text: name, sty: "p" }], LIMIT_FUNCTIONS.has(name), stops)];
    if (name === "operatorname") {
      const text = this.rawGroup();
      return [this.func([{ t: "run", text, sty: "p" }], false, stops)];
    }
    if (name in SYMBOLS) return [{ t: "run", text: SYMBOLS[name]! }];
    if (name in ACCENTS) return [{ t: "acc", chr: ACCENTS[name]!, e: this.argument(stops) }];
    if (name in FONTS) return styled(this.argument(stops), FONTS[name]!);
    switch (name) {
      case "frac":
      case "dfrac":
      case "tfrac":
      case "cfrac":
        return [{ t: "f", num: this.argument(stops), den: this.argument(stops) }];
      case "binom":
      case "dbinom":
      case "tbinom":
        return [{ t: "d", beg: "(", end: ")", e: [{ t: "f", num: this.argument(stops), den: this.argument(stops), noBar: true }] }];
      case "sqrt": {
        let deg: Node[] | undefined;
        const t = this.peek();
        if (t?.k === "char" && t.v === "[") {
          this.i++;
          deg = this.seq(new Set<Stop>(["rbracket"]));
          this.i++;
        }
        const node: Node = { t: "rad", e: this.argument(stops) };
        if (deg) node.deg = deg;
        return [node];
      }
      case "text":
      case "textrm":
      case "textit":
      case "textbf":
      case "mbox":
        return [{ t: "run", text: this.rawGroup(), nor: true }];
      case "overline":
      case "bar":
        return [{ t: "bar", top: true, e: this.argument(stops) }];
      case "underline":
        return [{ t: "bar", top: false, e: this.argument(stops) }];
      case "overbrace":
        return [{ t: "group", chr: "⏞", top: true, e: this.argument(stops) }];
      case "underbrace":
        return [{ t: "group", chr: "⏟", top: false, e: this.argument(stops) }];
      case "boxed":
        return [{ t: "box", e: this.argument(stops) }];
      case "overset":
      case "stackrel": {
        const over = this.argument(stops);
        return [{ t: "lim", low: false, lim: over, e: this.argument(stops) }];
      }
      case "underset": {
        const under = this.argument(stops);
        return [{ t: "lim", low: true, lim: under, e: this.argument(stops) }];
      }
      case "big":
      case "Big":
      case "bigg":
      case "Bigg":
      case "bigl":
      case "bigr":
      case "Bigl":
      case "Bigr":
        return undefined;
      default:
        throw invalid(`unknown command \\${name}`);
    }
  }

  private delimiter(): string {
    const t = this.toks[this.i++];
    if (!t) throw invalid("a delimiter is missing after \\left or \\right");
    if (t.k === "char") return t.v === "." ? "" : t.v;
    if (t.k === "cmd") {
      if (t.v === "{" || t.v === "}" || t.v === "|") return t.v === "|" ? "‖" : t.v;
      if (t.v in SYMBOLS) return SYMBOLS[t.v]!;
    }
    throw invalid(`"${show(t)}" can't be used as a delimiter`);
  }

  private leftRight(): Node {
    const beg = this.delimiter();
    const e = this.seq(new Set<Stop>(["right"]));
    const t = this.peek();
    if (!t || t.k !== "cmd" || t.v !== "right") throw invalid("\\left without \\right");
    this.i++;
    const end = this.delimiter();
    return { t: "d", beg, end, e };
  }

  private environment(): Node {
    const name = this.rawGroup();
    // array/alignedat take a column spec or count: skip it.
    if ((name === "array" || name === "alignedat") && this.peek()?.k === "open") this.rawGroup();
    const rows: Node[][][] = [[[]]];
    const stops = new Set<Stop>(["amp", "newline", "end"]);
    for (;;) {
      const row = rows[rows.length - 1]!;
      row[row.length - 1]!.push(...this.seq(stops));
      const t = this.toks[this.i++];
      if (!t) throw invalid(`\\begin{${name}} without \\end{${name}}`);
      if (t.k === "amp") row.push([]);
      else if (t.k === "newline") rows.push([[]]);
      else {
        const endName = this.rawGroup();
        if (endName !== name) throw invalid(`\\begin{${name}} ended by \\end{${endName}}`);
        break;
      }
    }
    // A trailing \\ leaves an empty last row.
    const last = rows[rows.length - 1]!;
    if (rows.length > 1 && last.length === 1 && last[0]!.length === 0) rows.pop();

    if (name === "cases") return { t: "d", beg: "{", end: "", e: [{ t: "m", rows }] };
    if (name === "aligned" || name === "align" || name === "align*" || name === "gathered" || name === "split" || name === "alignedat") {
      return { t: "eqArr", rows: rows.map((r) => r.flatMap((cell, ci) => (ci === 0 ? cell : [{ t: "run", text: "&" } as Node, ...cell]))) };
    }
    const delims = MATRIX_DELIMS[name] ?? (name === "array" ? ["", ""] : undefined);
    if (!delims) throw invalid(`unknown environment ${name}`);
    const m: Node = { t: "m", rows };
    return delims[0] || delims[1] ? { t: "d", beg: delims[0], end: delims[1], e: [m] } : m;
  }

  private nary(name: string, stops: Set<Stop>): Node {
    const { chr, integral } = NARY[name]!;
    let sub: Node[] | undefined;
    let sup: Node[] | undefined;
    for (;;) {
      const t = this.peek();
      if (t?.k === "cmd" && (t.v === "limits" || t.v === "nolimits")) this.i++;
      else if (t?.k === "sub" && sub === undefined) {
        this.i++;
        sub = this.argument(stops);
      } else if (t?.k === "sup" && sup === undefined) {
        this.i++;
        sup = this.argument(stops);
      } else break;
    }
    // The operand: everything up to the next + − = … at this level.
    const e: Node[] = [];
    while (!this.atStop(stops)) {
      const t = this.peek()!;
      if (t.k === "char" && TERM_BREAK.has(t.v)) break;
      if (t.k === "cmd" && (t.v in SYMBOLS) && TERM_BREAK.has(SYMBOLS[t.v]!)) break;
      const a = this.atomWithScripts(stops);
      if (a) e.push(...a);
    }
    const node: Node = { t: "nary", chr, integral, e };
    if (sub) node.sub = sub;
    if (sup) node.sup = sup;
    return node;
  }

  private func(name: Node[], limits: boolean, stops: Set<Stop>): Node {
    let fname: Node[] = name;
    let sub: Node[] | undefined;
    let sup: Node[] | undefined;
    for (;;) {
      const t = this.peek();
      if (t?.k === "cmd" && (t.v === "limits" || t.v === "nolimits")) this.i++;
      else if (t?.k === "sub" && sub === undefined) {
        this.i++;
        sub = this.argument(stops);
      } else if (t?.k === "sup" && sup === undefined) {
        this.i++;
        sup = this.argument(stops);
      } else break;
    }
    if (sub && limits) {
      fname = [{ t: "lim", low: true, e: fname, lim: sub }];
      sub = undefined;
    }
    if (sub || sup) {
      const s: Node = { t: "script", base: fname };
      if (sub) s.sub = sub;
      if (sup) s.sup = sup;
      fname = [s];
    }
    // The argument: the next atom (with its scripts), if any.
    const e = this.atStop(stops) || isTermBreak(this.peek()) ? [] : (this.atomWithScripts(stops) ?? []);
    return { t: "func", name: fname, e };
  }
}

function isTermBreak(t: Tok | undefined): boolean {
  return !!t && ((t.k === "char" && TERM_BREAK.has(t.v)) || (t.k === "cmd" && t.v in SYMBOLS && TERM_BREAK.has(SYMBOLS[t.v]!)));
}

function styled(nodes: Node[], fmt: Partial<Pick<Run, "sty" | "scr">>): Node[] {
  return nodes.map((n) => (n.t === "run" ? { ...n, ...fmt } : n));
}

function rawOf(t: Tok): string {
  switch (t.k) {
    case "cmd":
      return t.v.length === 1 ? t.v : `\\${t.v}`;
    case "char":
    case "num":
      return t.v;
    case "sub":
      return "_";
    case "sup":
      return "^";
    case "amp":
      return "&";
    case "newline":
      return "\n";
    default:
      return "";
  }
}

function show(t: Tok): string {
  switch (t.k) {
    case "open":
      return "{";
    case "close":
      return "}";
    case "cmd":
      return `\\${t.v}`;
    default:
      return rawOf(t);
  }
}

/* ───────────── OMML writer ───────────── */

function esc(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

const MATH_FONT = `<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>`;

function runXml(r: Run): string {
  const props: string[] = [];
  if (r.nor) props.push("<m:nor/>");
  if (r.scr) props.push(`<m:scr m:val="${r.scr}"/>`);
  if (r.sty) props.push(`<m:sty m:val="${r.sty}"/>`);
  const mrPr = props.length ? `<m:rPr>${props.join("")}</m:rPr>` : "";
  return `<m:r>${mrPr}${r.nor ? "" : MATH_FONT}<m:t xml:space="preserve">${esc(r.text)}</m:t></m:r>`;
}

function sameRunFormat(a: Run, b: Run): boolean {
  return a.sty === b.sty && a.scr === b.scr && a.nor === b.nor;
}

function seqXml(nodes: Node[]): string {
  let out = "";
  let pending: Run | undefined;
  const flush = () => {
    if (pending) out += runXml(pending);
    pending = undefined;
  };
  for (const n of nodes) {
    if (n.t === "run") {
      if (pending && sameRunFormat(pending, n)) pending = { ...pending, text: pending.text + n.text };
      else {
        flush();
        pending = { ...n };
      }
      continue;
    }
    flush();
    out += nodeXml(n);
  }
  flush();
  return out;
}

const ctrl = `<m:ctrlPr>${MATH_FONT}</m:ctrlPr>`;
const el = (name: string, nodes: Node[]) => `<m:${name}>${seqXml(nodes)}</m:${name}>`;

function nodeXml(n: Exclude<Node, Run>): string {
  switch (n.t) {
    case "f":
      return `<m:f>${n.noBar ? `<m:fPr><m:type m:val="noBar"/>${ctrl}</m:fPr>` : ""}${el("num", n.num)}${el("den", n.den)}</m:f>`;
    case "script":
      if (n.sub && n.sup) return `<m:sSubSup>${el("e", n.base)}${el("sub", n.sub)}${el("sup", n.sup)}</m:sSubSup>`;
      if (n.sub) return `<m:sSub>${el("e", n.base)}${el("sub", n.sub)}</m:sSub>`;
      if (n.sup) return `<m:sSup>${el("e", n.base)}${el("sup", n.sup)}</m:sSup>`;
      return seqXml(n.base);
    case "pre":
      return `<m:sPre>${el("sub", n.sub)}${el("sup", n.sup)}${el("e", n.base)}</m:sPre>`;
    case "rad":
      return n.deg && n.deg.length
        ? `<m:rad>${el("deg", n.deg)}${el("e", n.e)}</m:rad>`
        : `<m:rad><m:radPr><m:degHide m:val="1"/>${ctrl}</m:radPr><m:deg/>${el("e", n.e)}</m:rad>`;
    case "nary": {
      const props =
        (n.chr !== "∫" ? `<m:chr m:val="${n.chr}"/>` : "") +
        `<m:limLoc m:val="${n.integral ? "subSup" : "undOvr"}"/>` +
        (n.sub ? "" : `<m:subHide m:val="1"/>`) +
        (n.sup ? "" : `<m:supHide m:val="1"/>`);
      return `<m:nary><m:naryPr>${props}${ctrl}</m:naryPr>${el("sub", n.sub ?? [])}${el("sup", n.sup ?? [])}${el("e", n.e)}</m:nary>`;
    }
    case "d":
      return (
        `<m:d><m:dPr><m:begChr m:val="${esc(n.beg)}"/><m:endChr m:val="${esc(n.end)}"/>${ctrl}</m:dPr>` +
        `${el("e", n.e)}</m:d>`
      );
    case "func":
      return `<m:func><m:funcPr>${ctrl}</m:funcPr>${el("fName", n.name)}${el("e", n.e)}</m:func>`;
    case "lim":
      return n.low
        ? `<m:limLow>${el("e", n.e)}${el("lim", n.lim)}</m:limLow>`
        : `<m:limUpp>${el("e", n.e)}${el("lim", n.lim)}</m:limUpp>`;
    case "acc":
      return `<m:acc><m:accPr><m:chr m:val="${n.chr}"/>${ctrl}</m:accPr>${el("e", n.e)}</m:acc>`;
    case "bar":
      return `<m:bar><m:barPr><m:pos m:val="${n.top ? "top" : "bot"}"/>${ctrl}</m:barPr>${el("e", n.e)}</m:bar>`;
    case "group":
      return (
        `<m:groupChr><m:groupChrPr><m:chr m:val="${n.chr}"/><m:pos m:val="${n.top ? "top" : "bot"}"/>` +
        `<m:vertJc m:val="${n.top ? "bot" : "top"}"/>${ctrl}</m:groupChrPr>${el("e", n.e)}</m:groupChr>`
      );
    case "box":
      return `<m:borderBox>${el("e", n.e)}</m:borderBox>`;
    case "m": {
      const cols = Math.max(1, ...n.rows.map((r) => r.length));
      const mPr = `<m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val="${cols}"/><m:mcJc m:val="center"/></m:mcPr></m:mc></m:mcs>${ctrl}</m:mPr>`;
      const rows = n.rows
        .map((r) => `<m:mr>${Array.from({ length: cols }, (_, c) => el("e", r[c] ?? [])).join("")}</m:mr>`)
        .join("");
      return `<m:m>${mPr}${rows}</m:m>`;
    }
    case "eqArr":
      return `<m:eqArr>${n.rows.map((r) => el("e", r)).join("")}</m:eqArr>`;
  }
}

/** The m:oMath element for a LaTeX equation (namespaces declared by the caller). Throws INVALID_OP. */
export function latexToOmml(latex: string): string {
  const src = latex.trim().replace(/^\$+|\$+$/g, "").replace(/^\\\[|\\\]$/g, "").trim();
  if (!src) throw invalid("it is empty");
  const chars = [...src];
  const nodes = new Parser(tokenize(chars), chars).parseAll();
  return `<m:oMath>${seqXml(nodes)}</m:oMath>`;
}

/** Checks an agent's OMML: a single m:oMath or m:oMathPara, well-formed enough to insert. */
export function normalizeOmml(omml: string): string {
  const s = omml.trim();
  if (!/^<m:oMath(Para)?[\s>]/.test(s) || !/<\/m:oMath(Para)?>$/.test(s)) {
    throw new BridgeError("INVALID_OP", "omml must be one <m:oMath>…</m:oMath> (or m:oMathPara) element with the m: prefix.");
  }
  if (/<\/?w:(p|tbl|body)[\s>]/.test(s)) {
    throw new BridgeError("INVALID_OP", "omml can't contain paragraphs or tables; give only the equation.");
  }
  return s;
}

/** A display equation as a whole w:p, for insertOoxml. */
export function displayParagraphXml(oMath: string, align: "left" | "center" | "right" = "center"): string {
  const inner = oMath.startsWith("<m:oMathPara") ? oMath.replace(/<m:oMathParaPr>[\s\S]*?<\/m:oMathParaPr>/, "") : oMath;
  const body = inner.startsWith("<m:oMathPara")
    ? inner.replace(/^<m:oMathPara[^>]*>/, "").replace(/<\/m:oMathPara>$/, "")
    : inner;
  return `<w:p><m:oMathPara><m:oMathParaPr><m:jc m:val="${align === "center" ? "centerGroup" : align}"/></m:oMathParaPr>${body}</m:oMathPara></w:p>`;
}

/** Wraps body XML (w:p elements) in the minimal flat-OPC package Word's insertOoxml accepts. */
export function ooxmlPackage(bodyXml: string): string {
  return (
    `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">` +
    `<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
    `</Relationships></pkg:xmlData></pkg:part>` +
    `<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>` +
    `<w:document xmlns:w="${W_NS}" xmlns:m="${M_NS}"><w:body>${bodyXml}</w:body></w:document>` +
    `</pkg:xmlData></pkg:part></pkg:package>`
  );
}
