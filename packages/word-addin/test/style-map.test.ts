import { describe, expect, it } from "vitest";
import { alignmentOf, fontProps, headingBuiltIn } from "../src/word/style-map.js";

describe("style-map", () => {
  it("maps heading levels to built-in style ids", () => {
    expect(headingBuiltIn(1)).toBe("Heading1");
    expect(headingBuiltIn(9)).toBe("Heading9");
  });

  it("maps alignment names to Word's", () => {
    expect(alignmentOf("center")).toBe("Centered");
    expect(alignmentOf("justify")).toBe("Justified");
  });

  it("sets only what a run specifies, so the paragraph style decides the rest", () => {
    expect(fontProps({ text: "x" })).toEqual({});
    expect(fontProps({ text: "x", bold: false, underline: false })).toEqual({ bold: false, underline: "None" });
  });

  it("passes explicit formatting through, adding # to colors", () => {
    expect(fontProps({ text: "x", bold: true, color: "1F4E79", size: 12, font: "Arial", underline: true })).toMatchObject({
      bold: true,
      underline: "Single",
      color: "#1F4E79",
      size: 12,
      name: "Arial",
    });
  });
});
