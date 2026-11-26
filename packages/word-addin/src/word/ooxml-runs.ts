import { mergeRuns, type Run } from "@office-bridge/core";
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
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  const links = relationshipTargets(doc);
  const root = documentPart(doc);
  const out: Run[] = [];
  const first = firstDescendantNS(root, W, "p");
  if (!first) return [];
  walk(first, undefined, links, out);
  return mergeRuns(out);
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
