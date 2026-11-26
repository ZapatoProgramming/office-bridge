import { describe, expect, it } from "vitest";
import { groupParagraphs, type ParaInfo } from "../src/word/read-model.js";

const p = (guid: string, over: Partial<ParaInfo> = {}): ParaInfo => ({
  guid,
  text: guid,
  style: "Normal",
  styleBuiltIn: "Normal",
  isListItem: false,
  tableNestingLevel: 0,
  alignment: "Left",
  ...over,
});

describe("groupParagraphs", () => {
  it("classifies headings, list items and paragraphs", () => {
    const out = groupParagraphs(
      [p("a", { styleBuiltIn: "Heading2", style: "Título 2" }), p("b", { isListItem: true }), p("c")],
      [],
      [],
    );
    expect(out.map((x) => (x.kind === "para" ? [x.type, x.level] : [x.kind]))).toEqual([
      ["heading", 2],
      ["list_item", undefined],
      ["paragraph", undefined],
    ]);
  });

  it("reads a paragraph holding only a page break as a page break", () => {
    const out = groupParagraphs([p("a"), p("b", { text: "\f" }), p("c", { text: "\f\r" }), p("d", { text: "x\f" })], [], []);
    expect(out.map((x) => (x.kind === "para" ? x.type : x.kind))).toEqual(["paragraph", "page_break", "page_break", "paragraph"]);
  });

  it("reads a list paragraph as a list item, and a numbered heading as a heading", () => {
    const out = groupParagraphs(
      [
        p("a", { styleBuiltIn: "ListParagraph", style: "Párrafo de lista", isListItem: true }),
        p("b", { styleBuiltIn: "Heading1", style: "Título 1", isListItem: true }),
      ],
      [],
      [],
    );
    expect(out.map((x) => (x.kind === "para" ? x.type : x.kind))).toEqual(["list_item", "heading"]);
  });

  it("collapses the paragraphs of a table into one table block", () => {
    const out = groupParagraphs(
      [p("a"), p("c1", { tableNestingLevel: 1 }), p("c2", { tableNestingLevel: 1 }), p("b")],
      [{ firstGuid: "c1", values: [["x", "y"]], headerRowCount: 1, style: "Table Grid" }],
      [],
    );
    expect(out.map((x) => x.kind)).toEqual(["para", "table", "para"]);
  });

  it("separates two adjacent tables", () => {
    const out = groupParagraphs(
      [p("t1a", { tableNestingLevel: 1 }), p("t1b", { tableNestingLevel: 1 }), p("t2a", { tableNestingLevel: 1 })],
      [
        { firstGuid: "t1a", values: [["1"]], headerRowCount: 0, style: "" },
        { firstGuid: "t2a", values: [["2"]], headerRowCount: 0, style: "" },
      ],
      [],
    );
    expect(out.map((x) => (x.kind === "table" ? x.table.firstGuid : x.kind))).toEqual(["t1a", "t2a"]);
  });

  it("turns a content control into one opaque block", () => {
    const out = groupParagraphs([p("a"), p("k1"), p("k2"), p("b")], [], [
      { guids: ["k1", "k2"], title: "Fecha", text: "1 de enero" },
    ]);
    expect(out.map((x) => x.kind)).toEqual(["para", "opaque", "para"]);
    const opaque = out[1];
    expect(opaque).toMatchObject({ kind: "opaque", guid: "k1", opaqueKind: "content_control" });
  });

  it("collapses a table of contents into one opaque block", () => {
    const out = groupParagraphs(
      [p("toc1", { styleBuiltIn: "Toc1" }), p("toc2", { styleBuiltIn: "Toc2" }), p("h", { styleBuiltIn: "Heading1" })],
      [],
      [],
    );
    expect(out.map((x) => (x.kind === "opaque" ? x.opaqueKind : x.kind))).toEqual(["toc", "para"]);
  });
});
