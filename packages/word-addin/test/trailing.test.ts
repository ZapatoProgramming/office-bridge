import { describe, expect, it } from "vitest";
import { isAddedTrailing } from "../src/word/trailing.js";

describe("isAddedTrailing", () => {
  it("detects the empty paragraph Word adds after a table or break at the end", () => {
    expect(isAddedTrailing({ nextBefore: null, after: { id: "T", text: "" } })).toBe(true);
  });

  it("detects one Word inserted in the middle, before the paragraph that used to follow", () => {
    expect(isAddedTrailing({ nextBefore: "Y", after: { id: "T", text: "" } })).toBe(true);
  });

  it("leaves the paragraph that already followed, even when it's empty", () => {
    expect(isAddedTrailing({ nextBefore: "Y", after: { id: "Y", text: "" } })).toBe(false);
  });

  it("leaves a paragraph with text, and does nothing when nothing follows or we didn't look", () => {
    expect(isAddedTrailing({ nextBefore: null, after: { id: "T", text: "x" } })).toBe(false);
    expect(isAddedTrailing({ nextBefore: null })).toBe(false);
    expect(isAddedTrailing({ nextBefore: undefined, after: { id: "T", text: "" } })).toBe(false);
  });
});
