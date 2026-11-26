import { describe, expect, it } from "vitest";
import { chooseAnchor, rebindPositions } from "../src/word/anchor.js";

describe("chooseAnchor", () => {
  it("restores after the previous block when it exists", () => {
    expect(chooseAnchor({ prev: "p3", next: "p5", container: "body" }, new Set())).toEqual({ alias: "p3", where: "After" });
  });

  it("falls back to before the next block when the previous one is missing", () => {
    expect(chooseAnchor({ prev: "p3", next: "p5", container: "body" }, new Set(["p3"]))).toEqual({
      alias: "p5",
      where: "Before",
    });
    expect(chooseAnchor({ next: "t2", container: "body" }, new Set())).toEqual({ alias: "t2", where: "Before" });
  });

  it("falls back to the start of the container when neither neighbor exists", () => {
    expect(chooseAnchor({ prev: "p3", container: "header:1:primary" }, new Set(["p3"]))).toEqual({
      container: "header:1:primary",
      where: "Start",
    });
  });
});

describe("rebindPositions", () => {
  it("pairs each recorded alias with the guid at its paragraph index", () => {
    expect(rebindPositions([{ alias: "p4", index: 0 }, { alias: "t1", index: 2 }], ["g0", "g1", "g2"])).toEqual([
      { alias: "p4", guid: "g0" },
      { alias: "t1", guid: "g2" },
    ]);
  });

  it("skips positions beyond the restored paragraphs", () => {
    expect(rebindPositions([{ alias: "p4", index: 5 }], ["g0"])).toEqual([]);
  });
});
