import { ACCENTS, FUNCTIONS, M_NS, NARY, SYMBOLS } from "@office-bridge/core";

/**
 * Office Math (OMML) → LaTeX, the same notation the agent writes equations in. Word's own plain text
 * for an equation (",𝑝-𝑖.") is unreadable and unsearchable; this gives "p_i".
 */

const NARY_BY_CHR = new Map(Object.entries(NARY).map(([name, { chr }]) => [chr, name]));
const ACCENT_BY_CHR = new Map<string, string>();
for (const [name, chr] of Object.entries(ACCENTS)) if (!ACCENT_BY_CHR.has(chr)) ACCENT_BY_CHR.set(chr, name);
/** Symbols that read better as a command than as the character (operators keep their character). */
const AS_COMMAND = new Set(["infty", "partial", "nabla", "cdot", "times", "pm", "leq", "geq", "neq", "approx", "to", "in", "sum"]);
const COMMAND_BY_CHR = new Map<string, string>();
for (const [name, chr] of Object.entries(SYMBOLS)) if (AS_COMMAND.has(name) && !COMMAND_BY_CHR.has(chr)) COMMAND_BY_CHR.set(chr, name);

const SCRIPT_FONTS: Record<string, string> = {
  "double-struck": "mathbb",
  script: "mathcal",
  fraktur: "mathfrak",
  "sans-serif": "mathsf",
  monospace: "mathtt",
};

function kids(el: Element, name?: string): Element[] {
  const out: Element[] = [];
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) {
    if (c.namespaceURI === M_NS && (name === undefined || c.localName === name)) out.push(c);
  }
  return out;
}

function kid(el: Element, name: string): Element | undefined {
  return kids(el, name)[0];
}

function val(el: Element | undefined): string | undefined {
  if (!el) return undefined;
  return el.getAttributeNS(M_NS, "val") ?? el.getAttribute("m:val") ?? undefined;
}

function prop(el: Element, prName: string, name: string): string | undefined {
  const pr = kid(el, prName);
  return pr ? val(kid(pr, name)) : undefined;
}

/** Math italic letters (𝑝) back to plain ones (p); Word may store either. */
function plainLetters(s: string): string {
  return [...s]
    .map((ch) => {
      const cp = ch.codePointAt(0)!;
      if (cp === 0x210e) return "h";
      if (cp >= 0x1d434 && cp <= 0x1d467) {
        const i = cp - 0x1d434;
        return String.fromCharCode(i < 26 ? 65 + i : 97 + i - 26);
      }
      if (cp >= 0x1d6e2 && cp <= 0x1d71b) return ch; // italic Greek: leave as is
      return ch;
    })
    .join("");
}

function brace(s: string): string {
  const t = s.trim();
  // x^10 would read as x^1 0: only one character, or one command, goes without braces.
  if ([...t].length === 1 || /^\\[A-Za-z]+$/.test(t)) return t;
  return `{${t}}`;
}

function runText(r: Element): string {
  let text = "";
  for (const t of kids(r, "t")) text += t.textContent ?? "";
  // Word also allows w:t inside m:r for plain text runs.
  if (!text) for (let c = r.firstElementChild; c; c = c.nextElementSibling) if (c.localName === "t") text += c.textContent ?? "";
  text = plainLetters(text);
  const rPr = kid(r, "rPr");
  const nor = rPr ? kid(rPr, "nor") !== undefined : false;
  if (nor) return `\\text{${text}}`;
  const scr = rPr ? val(kid(rPr, "scr")) : undefined;
  const sty = rPr ? val(kid(rPr, "sty")) : undefined;
  if (scr && SCRIPT_FONTS[scr]) return `\\${SCRIPT_FONTS[scr]}{${text}}`;
  if (sty === "b" || sty === "bi") return `\\mathbf{${text}}`;
  if (sty === "p" && /^[A-Za-z]{2,}$/.test(text)) return FUNCTIONS.has(text) ? `\\${text}` : `\\mathrm{${text}}`;
  return [...text]
    .map((ch) => {
      if (ch === "−") return "-";
      if (ch === "∗") return "*";
      if (ch === "′") return "'";
      const cmd = COMMAND_BY_CHR.get(ch);
      return cmd ? `\\${cmd} ` : ch;
    })
    .join("")
    .replace(/ $/, "");
}

/** Children of an OMML container (m:e, m:num, m:oMath…) as LaTeX. */
export function seqToLatex(el: Element | undefined): string {
  if (!el) return "";
  let out = "";
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) {
    if (c.namespaceURI !== M_NS) continue;
    const piece = nodeToLatex(c);
    if (!piece) continue;
    // Keep commands apart from the letters after them (\alpha x, not \alphax).
    if (/\\[A-Za-z]+$/.test(out) && /^[A-Za-z]/.test(piece)) out += " ";
    out += piece;
  }
  return out;
}

function nodeToLatex(n: Element): string {
  switch (n.localName) {
    case "r":
      return runText(n);
    case "f": {
      const noBar = prop(n, "fPr", "type") === "noBar";
      const num = seqToLatex(kid(n, "num"));
      const den = seqToLatex(kid(n, "den"));
      return noBar ? `\\binom{${num}}{${den}}` : `\\frac{${num}}{${den}}`;
    }
    case "sSub":
      return `${base(kid(n, "e"))}_${brace(seqToLatex(kid(n, "sub")))}`;
    case "sSup":
      return `${base(kid(n, "e"))}^${brace(seqToLatex(kid(n, "sup")))}`;
    case "sSubSup":
      return `${base(kid(n, "e"))}_${brace(seqToLatex(kid(n, "sub")))}^${brace(seqToLatex(kid(n, "sup")))}`;
    case "sPre":
      return `{}_${brace(seqToLatex(kid(n, "sub")))}^${brace(seqToLatex(kid(n, "sup")))}${seqToLatex(kid(n, "e"))}`;
    case "rad": {
      const deg = seqToLatex(kid(n, "deg"));
      const hidden = prop(n, "radPr", "degHide");
      const e = seqToLatex(kid(n, "e"));
      return deg && hidden !== "1" && hidden !== "on" && hidden !== "true" ? `\\sqrt[${deg}]{${e}}` : `\\sqrt{${e}}`;
    }
    case "nary": {
      const chr = prop(n, "naryPr", "chr") ?? "∫";
      const name = NARY_BY_CHR.get(chr);
      let out = name ? `\\${name}` : chr;
      const sub = seqToLatex(kid(n, "sub"));
      const sup = seqToLatex(kid(n, "sup"));
      if (sub) out += `_${brace(sub)}`;
      if (sup) out += `^${brace(sup)}`;
      const e = seqToLatex(kid(n, "e"));
      return e ? `${out} ${e}` : out;
    }
    case "d": {
      const pr = kid(n, "dPr");
      const beg = pr && kid(pr, "begChr") ? (val(kid(pr, "begChr")) ?? "") : "(";
      const end = pr && kid(pr, "endChr") ? (val(kid(pr, "endChr")) ?? "") : ")";
      const sep = (pr && val(kid(pr, "sepChr"))) ?? "|";
      const inner = kids(n, "e").map(seqToLatex).join(sep === "|" ? "|" : sep);
      const only = kids(n, "e");
      const single = only.length === 1 ? only[0]!.firstElementChild : null;
      if (beg === "{" && end === "" && single?.localName === "m") return cases(single);
      if (single?.localName === "m" && only[0]!.children.length === 1) {
        const env = { "(": "pmatrix", "[": "bmatrix", "{": "Bmatrix", "|": "vmatrix", "‖": "Vmatrix" }[beg];
        if (env) return matrix(single, env);
      }
      if ((beg === "(" && end === ")") || (beg === "[" && end === "]")) return `${beg}${inner}${end}`;
      const left = beg === "" ? "." : beg === "{" ? "\\{" : beg;
      const right = end === "" ? "." : end === "}" ? "\\}" : end;
      return `\\left${left}${inner}\\right${right}`;
    }
    case "func": {
      const name = seqToLatex(kid(n, "fName"));
      const e = seqToLatex(kid(n, "e"));
      return e ? `${name} ${e}` : name;
    }
    case "limLow": {
      const e = seqToLatex(kid(n, "e"));
      const lim = seqToLatex(kid(n, "lim"));
      return /^\\[A-Za-z]+$/.test(e) ? `${e}_${brace(lim)}` : `\\underset{${lim}}{${e}}`;
    }
    case "limUpp":
      return `\\overset{${seqToLatex(kid(n, "lim"))}}{${seqToLatex(kid(n, "e"))}}`;
    case "acc": {
      const chr = prop(n, "accPr", "chr") ?? "̂";
      const name = ACCENT_BY_CHR.get(chr) ?? "hat";
      return `\\${name}{${seqToLatex(kid(n, "e"))}}`;
    }
    case "bar":
      return prop(n, "barPr", "pos") === "bot"
        ? `\\underline{${seqToLatex(kid(n, "e"))}}`
        : `\\overline{${seqToLatex(kid(n, "e"))}}`;
    case "groupChr": {
      const chr = prop(n, "groupChrPr", "chr") ?? "⏟";
      const pos = prop(n, "groupChrPr", "pos") ?? "bot";
      const e = seqToLatex(kid(n, "e"));
      if (chr === "⏞" || (chr !== "⏟" && pos === "top")) return `\\overbrace{${e}}`;
      return `\\underbrace{${e}}`;
    }
    case "borderBox":
    case "box":
      return n.localName === "borderBox" ? `\\boxed{${seqToLatex(kid(n, "e"))}}` : seqToLatex(kid(n, "e"));
    case "m":
      return matrix(n, "matrix");
    case "eqArr":
      return `\\begin{aligned}${kids(n, "e").map(seqToLatex).join(" \\\\ ")}\\end{aligned}`;
    case "phant":
      return "";
    case "oMath":
      return seqToLatex(n);
    default:
      // Unknown structures: keep whatever text they hold.
      return kids(n).map(nodeToLatex).join("");
  }
}

function base(e: Element | undefined): string {
  const s = seqToLatex(e);
  // A base that is itself a script or a sum needs braces to stay one base.
  return /[_^ ]/.test(s) && !/^\\[A-Za-z]+$/.test(s) ? `{${s}}` : s;
}

function rows(m: Element): string {
  return kids(m, "mr")
    .map((mr) => kids(mr, "e").map(seqToLatex).join(" & "))
    .join(" \\\\ ");
}

function matrix(m: Element, env: string): string {
  return `\\begin{${env}}${rows(m)}\\end{${env}}`;
}

function cases(m: Element): string {
  return `\\begin{cases}${rows(m)}\\end{cases}`;
}

/** LaTeX for an m:oMath or m:oMathPara element (all its equations, one per line). */
export function ommlToLatex(el: Element): string {
  if (el.localName === "oMathPara") return kids(el, "oMath").map(seqToLatex).join(" \\\\ ");
  return seqToLatex(el);
}

/**
 * True when Word's plain text for a paragraph may hold an equation: Word writes math letters as
 * Mathematical Alphanumeric Symbols (𝑝) or uses math-only characters. Only those paragraphs are
 * worth reading as OOXML in text mode.
 */
export function mayContainMath(text: string): boolean {
  return /[\u{1D400}-\u{1D7FF}⁡-⁤∶■▒]/u.test(text);
}
