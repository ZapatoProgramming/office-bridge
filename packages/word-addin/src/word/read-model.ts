/** Pure grouping of Word paragraphs into agent-facing blocks (no Office.js here, so it's testable). */

export interface ParaInfo {
  guid: string;
  text: string;
  style: string;
  styleBuiltIn: string;
  isListItem: boolean;
  tableNestingLevel: number;
  alignment: string;
}

export interface TableInfo {
  /** uniqueLocalId of the first paragraph of the first cell: the table's identity. */
  firstGuid: string;
  values: string[][];
  headerRowCount: number;
  style: string;
}

export interface ControlInfo {
  guids: string[];
  title: string;
  text: string;
}

export type Proto =
  | { kind: "para"; para: ParaInfo; type: "heading" | "paragraph" | "list_item" | "page_break"; level?: number }
  | { kind: "table"; table: TableInfo }
  | { kind: "opaque"; guid: string; opaqueKind: string; summary: string };

const HEADING_RE = /^Heading([1-9])$/;
const TOC_RE = /^Toc[1-9]$/;
/** Word shows a page break (and a section break) as a form feed; such a paragraph holds nothing else. */
const BREAK_ONLY_RE = /^\f+\r?$/;

export function groupParagraphs(paras: ParaInfo[], tables: TableInfo[], controls: ControlInfo[]): Proto[] {
  const tableByFirst = new Map(tables.map((t) => [t.firstGuid, t]));
  const controlByGuid = new Map<string, number>();
  controls.forEach((c, i) => c.guids.forEach((g) => controlByGuid.set(g, i)));
  const emittedControls = new Set<number>();
  const out: Proto[] = [];

  for (const p of paras) {
    if (p.tableNestingLevel > 0) {
      const t = tableByFirst.get(p.guid);
      if (t) out.push({ kind: "table", table: t });
      continue;
    }
    const cc = controlByGuid.get(p.guid);
    if (cc !== undefined) {
      if (!emittedControls.has(cc)) {
        emittedControls.add(cc);
        const c = controls[cc]!;
        out.push({
          kind: "opaque",
          guid: c.guids[0]!,
          opaqueKind: "content_control",
          summary: summarize(`${c.title ? `${c.title}: ` : ""}${c.text}`),
        });
      }
      continue;
    }
    if (TOC_RE.test(p.styleBuiltIn)) {
      const last = out[out.length - 1];
      if (!(last?.kind === "opaque" && last.opaqueKind === "toc")) {
        out.push({ kind: "opaque", guid: p.guid, opaqueKind: "toc", summary: "Table of contents" });
      }
      continue;
    }
    if (BREAK_ONLY_RE.test(p.text)) {
      out.push({ kind: "para", para: p, type: "page_break" });
      continue;
    }
    const heading = HEADING_RE.exec(p.styleBuiltIn);
    if (heading) out.push({ kind: "para", para: p, type: "heading", level: Number(heading[1]) });
    else if (p.isListItem) out.push({ kind: "para", para: p, type: "list_item" });
    else out.push({ kind: "para", para: p, type: "paragraph" });
  }
  return out;
}

export function summarize(text: string, max = 120): string {
  const flat = text.replace(/\s+/g, " ").trim();
  return flat.length > max ? `${flat.slice(0, max - 1)}…` : flat;
}
