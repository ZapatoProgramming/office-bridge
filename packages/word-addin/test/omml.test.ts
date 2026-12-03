import { latexToOmml, M_NS, W_NS } from "@office-bridge/core";
import { describe, expect, it } from "vitest";
import { mayContainMath, ommlToLatex } from "../src/word/omml.js";

/** OMML as Word gives it: m: and w: declared on an ancestor. */
function parse(omml: string): Element {
  const doc = new DOMParser().parseFromString(`<root xmlns:m="${M_NS}" xmlns:w="${W_NS}">${omml}</root>`, "application/xml");
  return doc.documentElement.firstElementChild!;
}

const roundTrip = (latex: string) => ommlToLatex(parse(latexToOmml(latex)));

describe("ommlToLatex", () => {
  it("reads Word's equations as LaTeX, not as Word's plain text", () => {
    const word = `<m:oMath xmlns:m="${M_NS}"><m:sSub><m:e><m:r><m:t>𝑝</m:t></m:r></m:e><m:sub><m:r><m:t>𝑖</m:t></m:r></m:sub></m:sSub></m:oMath>`;
    expect(ommlToLatex(parse(word))).toBe("p_i");
  });

  it.each([
    ["p_i", "p_i"],
    ["x^{10}", "x^{10}"],
    ["\\frac{a+b}{2}", "\\frac{a+b}{2}"],
    ["\\sqrt{x}", "\\sqrt{x}"],
    ["\\sqrt[3]{x}", "\\sqrt[3]{x}"],
    ["\\sum_{i=1}^{n} x_i", "\\sum_{i=1}^n x_i"],
    ["\\alpha + \\beta", "α+β"],
    ["\\sin x", "\\sin x"],
    ["\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}", "\\begin{pmatrix}a & b \\\\ c & d\\end{pmatrix}"],
    ["(a+b)", "(a+b)"],
    ["\\hat{x}", "\\hat{x}"],
    ["\\text{si } x", "\\text{si }x"],
  ])("%s reads back as %s", (latex, expected) => {
    expect(roundTrip(latex)).toBe(expected);
  });

  it("reads Word's math letters as plain ones", () => {
    expect(mayContainMath(",𝑝-𝑖.")).toBe(true);
    expect(mayContainMath("Texto normal")).toBe(false);
  });
});
