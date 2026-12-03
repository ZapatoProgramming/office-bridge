import { describe, expect, it } from "vitest";
import { ooxmlParagraph, ooxmlTableCells, ooxmlToRuns } from "../src/word/ooxml-runs.js";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
const sub = (b: string, i: string) =>
  `<m:sSub><m:e><m:r><m:t>${b}</m:t></m:r></m:e><m:sub><m:r><m:t>${i}</m:t></m:r></m:sub></m:sSub>`;

function pkg(paragraphXml: string, rels = ""): string {
  return `<?xml version="1.0" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
  <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <pkg:xmlData>
      <w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:m="${M}"><w:body>${paragraphXml}</w:body></w:document>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>
    </pkg:xmlData>
  </pkg:part>
</pkg:package>`;
}

describe("ooxmlToRuns", () => {
  it("reads a bold lead-in followed by plain text", () => {
    const xml = pkg(
      `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Clave:</w:t></w:r><w:r><w:t xml:space="preserve"> texto</w:t></w:r></w:p>`,
    );
    expect(ooxmlToRuns(xml)).toEqual([{ text: "Clave:", bold: true }, { text: " texto" }]);
  });

  it("merges contiguous runs with the same formatting", () => {
    const xml = pkg(`<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>ab</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>cd</w:t></w:r></w:p>`);
    expect(ooxmlToRuns(xml)).toEqual([{ text: "abcd", italic: true }]);
  });

  it("treats w:val=0 as off and reads size, color, font and highlight", () => {
    const xml = pkg(
      `<w:p><w:r><w:rPr><w:b w:val="0"/><w:rFonts w:ascii="Arial"/><w:color w:val="1F4E79"/><w:sz w:val="28"/><w:highlight w:val="yellow"/></w:rPr><w:t>x</w:t></w:r></w:p>`,
    );
    expect(ooxmlToRuns(xml)).toEqual([{ text: "x", font: "Arial", color: "#1F4E79", size: 14, highlight: "yellow" }]);
  });

  it("resolves hyperlinks through the relationships part", () => {
    const xml = pkg(
      `<w:p><w:hyperlink r:id="rId9"><w:r><w:t>sitio</w:t></w:r></w:hyperlink></w:p>`,
      `<Relationship Id="rId9" Type="${R}/hyperlink" Target="https://example.com" TargetMode="External"/>`,
    );
    expect(ooxmlToRuns(xml)).toEqual([{ text: "sitio", link: "https://example.com" }]);
  });

  it("turns tabs and line breaks into characters", () => {
    const xml = pkg(`<w:p><w:r><w:t>a</w:t><w:tab/><w:t>b</w:t><w:br/><w:t>c</w:t></w:r></w:p>`);
    expect(ooxmlToRuns(xml)).toEqual([{ text: "a\tb\nc" }]);
  });

  it("reads an inline equation as a LaTeX run", () => {
    const xml = pkg(`<w:p><w:r><w:t xml:space="preserve">Sea </w:t></w:r><m:oMath>${sub("𝑝", "𝑖")}</m:oMath><w:r><w:t xml:space="preserve"> la probabilidad</w:t></w:r></w:p>`);
    expect(ooxmlToRuns(xml)).toEqual([{ text: "Sea " }, { text: "p_i", math: true }, { text: " la probabilidad" }]);
  });

  it("reads a paragraph holding only a display equation as an equation, with its alignment", () => {
    const xml = pkg(
      `<w:p><m:oMathPara><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr><m:oMath>${sub("x", "1")}</m:oMath></m:oMathPara></w:p>`,
    );
    expect(ooxmlParagraph(xml).equation).toEqual({ latex: "x_1", align: "left" });
    const centered = pkg(`<w:p><m:oMathPara><m:oMath>${sub("x", "1")}</m:oMath></m:oMathPara></w:p>`);
    expect(ooxmlParagraph(centered).equation).toEqual({ latex: "x_1" });
  });

  it("doesn't take a paragraph with text around a display equation for an equation", () => {
    const xml = pkg(`<w:p><w:r><w:t>Donde</w:t></w:r><m:oMathPara><m:oMath>${sub("x", "1")}</m:oMath></m:oMathPara></w:p>`);
    expect(ooxmlParagraph(xml).equation).toBeUndefined();
  });
});

describe("ooxmlTableCells", () => {
  it("reads text, inline formatting, shading and alignment per cell", () => {
    const xml = pkg(`<w:tbl>
      <w:tr>
        <w:tc><w:tcPr><w:shd w:val="clear" w:fill="D9E2F3"/></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Nombre</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Valor</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><m:oMath>${sub("p", "i")}</m:oMath></w:p></w:tc>
      </w:tr>
    </w:tbl><w:p/>`);
    expect(ooxmlTableCells(xml)).toEqual([
      [
        { text: "Nombre", runs: [{ text: "Nombre", bold: true }], fill: "#D9E2F3", align: "center" },
        { text: "Valor" },
      ],
      [{ text: "a\nb" }, { text: "p_i", runs: [{ text: "p_i", math: true }] }],
    ]);
  });
});
