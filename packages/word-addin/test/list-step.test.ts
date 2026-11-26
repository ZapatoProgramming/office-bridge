import { describe, expect, it } from "vitest";
import { listStep } from "../src/word/list-step.js";

describe("listStep", () => {
  it("attaches to the list this insert is building when the kind matches", () => {
    expect(listStep({ kind: "bullet", building: "bullet", inheritsList: true, first: false })).toBe("attach");
  });

  it("starts a new list when the kind changes, even though the paragraph inherited the previous list", () => {
    // A numbered item right after bullets inherits the bullet list from the paragraph before it.
    expect(listStep({ kind: "number", building: "bullet", inheritsList: true, first: false })).toBe("start_new");
  });

  it("continues the anchor's list when the first block matches its kind", () => {
    expect(listStep({ kind: "bullet", inheritsList: true, first: true, inheritedKind: "bullet" })).toBe("continue_anchor");
  });

  it("starts a new list after an anchor of the other kind", () => {
    expect(listStep({ kind: "bullet", inheritsList: true, first: true, inheritedKind: "number" })).toBe("start_new");
  });

  it("starts a new list when membership leaked through a later non-list block", () => {
    // bullets → paragraph → bullets: the paragraph's inherited membership is not the anchor's list.
    expect(listStep({ kind: "bullet", inheritsList: true, first: false, inheritedKind: "bullet" })).toBe("start_new");
  });

  it("starts a new list after a heading or a plain paragraph", () => {
    expect(listStep({ kind: "bullet", inheritsList: false, first: true })).toBe("start_new");
    expect(listStep({ kind: "number", inheritsList: false, first: false })).toBe("start_new");
  });
});
