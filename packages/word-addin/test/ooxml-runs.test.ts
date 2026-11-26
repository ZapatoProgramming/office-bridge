import { describe, expect, it } from "vitest";
import { ooxmlToRuns } from "../src/word/ooxml-runs.js";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

function pkg(paragraphXml: string, rels = ""): string {
  return `<?xml version="1.0" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
  <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <pkg:xmlData>
      <w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${paragraphXml}</w:body></w:document>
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
});
