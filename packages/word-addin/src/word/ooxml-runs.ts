import { M_NS, mergeRuns, type Align, type ReadCell, type Run } from "@office-bridge/core";
import { ommlToLatex } from "./omml.js";
import { descendantsNS, firstDescendantNS } from "./xml-dom.js";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG = "http://schemas.microsoft.com/office/2006/xmlPackage";
const RELS = "http://schemas.openxmlformats.org/package/2006/relationships";

/**
 * Inline formatting of a paragraph from the OOXML Word returns for it (getOoxml).
 * Office.js exposes no "runs", so this is the only way to read bold/italic/links per span.
 */
export function ooxmlToRuns(xml: string): Run[] {
  return ooxmlParagraph(xml).runs;
}

export interface ParagraphContent {
  runs: Run[];
  /** Set when the paragraph is a display equation and nothing else. */
  equation?: { latex: string; align?: Align };
}

/** Runs of the first paragraph; equations come back as runs with math: true (LaTeX). */
export function ooxmlParagraph(xml: string): ParagraphContent {
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  const links = relationshipTargets(doc);
  const root = documentPart(doc);
  const first = firstDescendantNS(root, W, "p");
  if (!first) return { runs: [] };
  const out: Run[] = [];
  walk(first, undefined, links, out);
  const runs = mergeRuns(out);
  const para = displayEquation(first, runs);
  return para ? { runs, equation: para } : { runs };
}

/** A paragraph holding only an m:oMathPara (blank text around it aside) is a display equation. */
function displayEquation(p: Element, runs: Run[]): ParagraphContent["equation"] {
  let mathPara: Element | undefined;
  for (let c = p.firstElementChild; c; c = c.nextElementSibling) {
    if (c.namespaceURI === M_NS && c.localName === "oMathPara") mathPara = mathPara ?? c;
  }
  if (!mathPara || runs.some((r) => !r.math && r.text.trim() !== "")) return undefined;
  const latex = runs.filter((r) => r.math).map((r) => r.text).join(" \\\\ ");
  const jcEl = firstDescendantNS(mathPara, M_NS, "jc");
  const jc = jcEl ? (jcEl.getAttributeNS(M_NS, "val") ?? jcEl.getAttribute("m:val")) : null;
  const align: Align | undefined = jc === "left" ? "left" : jc === "right" ? "right" : undefined;
  return align ? { latex, align } : { latex };
}

/**
 * Cells of the first table, row by row: text (paragraphs joined by newlines), formatted runs when
 * there is inline formatting, shading and alignment. Nested tables are left out.
 */
export function ooxmlTableCells(xml: string): ReadCell[][] {
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  const links = relationshipTargets(doc);
  const tbl = firstDescendantNS(documentPart(doc), W, "tbl");
  if (!tbl) return [];
  return children(tbl, "tr").map((tr) =>
    children(tr, "tc").map((tc) => {
      const runs: Run[] = [];
      let align: Align | undefined;
      children(tc, "p").forEach((p, i) => {
        if (i > 0) runs.push({ text: "\n" });
        walk(p, undefined, links, runs);
        if (i === 0) align = paragraphAlign(p);
      });
      const merged = mergeRuns(runs);
      const cell: ReadCell = { text: merged.map((r) => r.text).join("") };
      if (merged.some((r) => Object.keys(r).length > 1)) cell.runs = merged;
      const tcPr = child(tc, "tcPr");
      const shd = tcPr ? child(tcPr, "shd") : undefined;
      const fill = shd ? (shd.getAttributeNS(W, "fill") ?? shd.getAttribute("w:fill")) : null;
      if (fill && fill !== "auto" && /^[0-9A-Fa-f]{6}$/.test(fill)) cell.fill = `#${fill.toUpperCase()}`;
      if (align && align !== "left") cell.align = align;
      return cell;
    }),
  );
}

function paragraphAlign(p: Element): Align | undefined {
  const pPr = child(p, "pPr");
  const jc = pPr ? child(pPr, "jc") : undefined;
  switch (jc ? val(jc) : undefined) {
    case "center":
      return "center";
    case "right":
    case "end":
      return "right";
    case "both":
    case "distribute":
      return "justify";
    case "left":
    case "start":
      return "left";
    default:
      return undefined;
  }
}

function children(el: Element, name: string): Element[] {
  const out: Element[] = [];
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) {
    if (c.namespaceURI === W && c.localName === name) out.push(c);
    // Rows and cells can sit inside content controls or custom XML wrappers.
    else if (c.namespaceURI === W && (c.localName === "sdt" || c.localName === "customXml")) {
      const content = c.localName === "sdt" ? child(c, "sdtContent") : c;
      if (content) out.push(...children(content, name));
    }
  }
  return out;
}

function documentPart(doc: Document): Element {
  for (const part of descendantsNS(doc, PKG, "part")) {
    if (part.getAttributeNS(PKG, "name") === "/word/document.xml" || part.getAttribute("pkg:name") === "/word/document.xml") {
      return part;
    }
  }
  return doc.documentElement;
}

function relationshipTargets(doc: Document): Map<string, string> {
  const map = new Map<string, string>();
  for (const r of descendantsNS(doc, RELS, "Relationship")) {
    const id = r.getAttribute("Id");
    const target = r.getAttribute("Target");
    if (id && target && (r.getAttribute("Type") ?? "").endsWith("/hyperlink")) map.set(id, target);
  }
  return map;
}

function walk(node: Element, link: string | undefined, links: Map<string, string>, out: Run[]): void {
  for (let child = node.firstElementChild; child; child = child.nextElementSibling) {
    if (child.namespaceURI === M_NS && (child.localName === "oMath" || child.localName === "oMathPara")) {
      const latex = ommlToLatex(child).trim();
      if (latex) out.push({ text: latex, math: true });
      continue;
    }
    if (child.namespaceURI !== W) continue;
    if (child.localName === "r") out.push(readRun(child, link));
    else if (child.localName === "hyperlink") {
      const id = child.getAttributeNS(R, "id") ?? child.getAttribute("r:id");
      const anchor = child.getAttributeNS(W, "anchor") ?? child.getAttribute("w:anchor");
      walk(child, (id && links.get(id)) || (anchor ? `#${anchor}` : link), links, out);
    } else if (child.localName === "ins" || child.localName === "smartTag" || child.localName === "sdtContent" || child.localName === "sdt") {
      walk(child, link, links, out);
    }
  }
}

function readRun(r: Element, link: string | undefined): Run {
  let text = "";
  for (let c = r.firstElementChild; c; c = c.nextElementSibling) {
    if (c.namespaceURI !== W) continue;
    if (c.localName === "t") text += c.textContent ?? "";
    else if (c.localName === "tab") text += "\t";
    else if (c.localName === "br" || c.localName === "cr") text += "\n";
  }
  const run: Run = { text };
  const rPr = child(r, "rPr");
  if (rPr) {
    if (toggle(rPr, "b")) run.bold = true;
    if (toggle(rPr, "i")) run.italic = true;
    const u = child(rPr, "u");
    if (u && val(u) !== "none") run.underline = true;
    if (toggle(rPr, "strike")) run.strike = true;
    const vert = child(rPr, "vertAlign");
    if (vert && val(vert) === "superscript") run.superscript = true;
    if (vert && val(vert) === "subscript") run.subscript = true;
    const color = child(rPr, "color");
    const colorVal = color ? val(color) : undefined;
    if (colorVal && colorVal !== "auto") run.color = `#${colorVal}`;
    const hl = child(rPr, "highlight");
    const hlVal = hl ? val(hl) : undefined;
    if (hlVal && hlVal !== "none") run.highlight = hlVal;
    const fonts = child(rPr, "rFonts");
    const ascii = fonts ? (fonts.getAttributeNS(W, "ascii") ?? fonts.getAttribute("w:ascii")) : null;
    if (ascii) run.font = ascii;
    const sz = child(rPr, "sz");
    const szVal = sz ? Number.parseInt(val(sz) ?? "", 10) : Number.NaN;
    if (!Number.isNaN(szVal)) run.size = szVal / 2;
    const rStyle = child(rPr, "rStyle");
    const styleVal = rStyle ? val(rStyle) : undefined;
    if (styleVal) run.char_style = styleVal;
  }
  if (link) run.link = link;
  return run;
}

function child(el: Element, name: string): Element | undefined {
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) {
    if (c.namespaceURI === W && c.localName === name) return c;
  }
  return undefined;
}

function val(el: Element): string | undefined {
  return el.getAttributeNS(W, "val") ?? el.getAttribute("w:val") ?? undefined;
}

/** OOXML toggles: present means on, unless w:val is 0/false/off. */
function toggle(rPr: Element, name: string): boolean {
  const el = child(rPr, name);
  if (!el) return false;
  const v = val(el);
  return v === undefined || !["0", "false", "off"].includes(v);
}
