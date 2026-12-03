import { describe, expect, it } from "vitest";
import { contentToRuns, parseInlineMd } from "../../src/hosts/word/md.js";

describe("parseInlineMd", () => {
  it("splits a bold lead-in from the rest of the text", () => {
    expect(parseInlineMd("**Clave:** texto")).toEqual([{ text: "Clave:", bold: true }, { text: " texto" }]);
  });

  it("parses italic, code and links", () => {
    expect(parseInlineMd("*a* `b` [c](https://x.y)")).toEqual([
      { text: "a", italic: true },
      { text: " " },
      { text: "b", font: "Consolas" },
      { text: " " },
      { text: "c", link: "https://x.y" },
    ]);
  });

  it("supports italic nested in bold", () => {
    expect(parseInlineMd("**a *b* c**")).toEqual([
      { text: "a ", bold: true },
      { text: "b", bold: true, italic: true },
      { text: " c", bold: true },
    ]);
  });

  it("keeps escaped markers literally", () => {
    expect(parseInlineMd("a \\* b")).toEqual([{ text: "a * b" }]);
    expect(parseInlineMd("\\*\\*not bold\\*\\*")).toEqual([{ text: "**not bold**" }]);
  });

  it("keeps unclosed markers as literal text without losing characters", () => {
    expect(parseInlineMd("**sin cerrar")).toEqual([{ text: "**sin cerrar" }]);
    expect(parseInlineMd("2 * 3 = 6")).toEqual([{ text: "2 * 3 = 6" }]);
    expect(parseInlineMd("[texto sin url")).toEqual([{ text: "[texto sin url" }]);
  });

  it("merges adjacent runs with the same formatting", () => {
    expect(parseInlineMd("**a****b**")).toEqual([{ text: "ab", bold: true }]);
  });

  it("returns no runs for an empty string", () => {
    expect(parseInlineMd("")).toEqual([]);
  });
});

describe("contentToRuns", () => {
  it("converts each content form to runs", () => {
    expect(contentToRuns({ text: "plain" })).toEqual([{ text: "plain" }]);
    expect(contentToRuns({ md: "**b**" })).toEqual([{ text: "b", bold: true }]);
    expect(contentToRuns({ runs: [{ text: "r", italic: true }] })).toEqual([{ text: "r", italic: true }]);
    expect(contentToRuns({})).toEqual([]);
  });
});

describe("inline math in md", () => {
  it("turns $…$ into an equation run", () => {
    expect(parseInlineMd("Sea $p_i$ la probabilidad")).toEqual([
      { text: "Sea " },
      { text: "p_i", math: true },
      { text: " la probabilidad" },
    ]);
  });

  it("leaves prices and lone dollar signs alone", () => {
    expect(parseInlineMd("Cuesta $5 y $10")).toEqual([{ text: "Cuesta $5 y $10" }]);
    expect(parseInlineMd("de $ a $")).toEqual([{ text: "de $ a $" }]);
  });

  it("keeps two equations side by side apart, and markdown inside math as math", () => {
    expect(parseInlineMd("$a$$b$")).toEqual([
      { text: "a", math: true },
      { text: "b", math: true },
    ]);
    // Word draws equations in its math font: bold around them doesn't apply.
    expect(parseInlineMd("**$x*y$**")).toEqual([{ text: "x*y", math: true }]);
  });
});
