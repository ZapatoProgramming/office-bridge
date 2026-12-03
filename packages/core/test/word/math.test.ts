import { describe, expect, it } from "vitest";
import { displayParagraphXml, latexToOmml, normalizeOmml, ooxmlPackage } from "../../src/hosts/word/math.js";

const strip = (xml: string) => xml.replace(/ xmlns:\w+="[^"]*"/g, "");

describe("latexToOmml", () => {
  it("writes a subscript", () => {
    const x = strip(latexToOmml("p_i"));
    expect(x).toContain("<m:sSub>");
    expect(x).toMatch(/<m:e><m:r>.*<m:t[^>]*>p<\/m:t><\/m:r><\/m:e>/);
    expect(x).toMatch(/<m:sub><m:r>.*<m:t[^>]*>i<\/m:t><\/m:r><\/m:sub>/);
  });

  it("handles fractions, roots, sums, functions, matrices and text", () => {
    const x = strip(latexToOmml("\\frac{a+b}{2} = \\sqrt[3]{x} + \\sum_{i=1}^{n} x_i + \\sin x + \\text{si } x"));
    for (const tag of ["<m:f>", "<m:rad>", "<m:nary>", "<m:func>", "<m:nor/>"]) expect(x).toContain(tag);
    expect(x).toContain(">si </m:t>");
    const m = strip(latexToOmml("\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}"));
    expect(m).toContain("<m:m>");
    expect((m.match(/<m:mr>/g) ?? []).length).toBe(2);
  });

  it("refuses unknown commands and unbalanced braces with INVALID_OP", () => {
    expect(() => latexToOmml("\\foo{x}")).toThrow(expect.objectContaining({ code: "INVALID_OP" }));
    expect(() => latexToOmml("\\frac{a}{b")).toThrow(expect.objectContaining({ code: "INVALID_OP" }));
  });

  it("escapes XML in the text", () => {
    expect(latexToOmml("a < b")).toContain("&lt;");
  });
});

describe("OMML packaging", () => {
  it("accepts OMML with or without the namespace and wraps it in a display paragraph", () => {
    const omml = normalizeOmml(" <m:oMath><m:r><m:t>x</m:t></m:r></m:oMath> ");
    expect(omml).toBe("<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>");
    const p = displayParagraphXml(omml, "left");
    expect(p).toContain("<m:oMathPara>");
    expect(p).toContain('m:val="left"');
    expect(ooxmlPackage(p)).toContain('xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"');
  });

  it("rejects OMML that isn't an equation", () => {
    expect(() => normalizeOmml("<w:p/>")).toThrow(expect.objectContaining({ code: "INVALID_OP" }));
  });
});
