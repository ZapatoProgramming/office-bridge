import { describe, expect, it } from "vitest";
import { parseContainer } from "../src/word/containers.js";

describe("parseContainer", () => {
  it("parses the body", () => {
    expect(parseContainer("body")).toEqual({ kind: "body" });
  });

  it("maps header/footer types to Word's names", () => {
    expect(parseContainer("header:2:first")).toEqual({ kind: "header", section: 2, type: "FirstPage" });
    expect(parseContainer("footer:1:primary")).toEqual({ kind: "footer", section: 1, type: "Primary" });
    expect(parseContainer("footer:3:even")).toEqual({ kind: "footer", section: 3, type: "EvenPages" });
  });

  it("rejects malformed names and section 0", () => {
    expect(() => parseContainer("header:first")).toThrow();
    expect(() => parseContainer("sidebar")).toThrow();
    expect(() => parseContainer("header:0:primary")).toThrow();
  });
});
