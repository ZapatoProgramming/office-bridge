import { AliasMap, ChangeTracker } from "@office-bridge/core";
import { describe, expect, it } from "vitest";
import { followMoves } from "../src/word/id-moves.js";

describe("followMoves", () => {
  it("keeps the anchor's alias on its text when Word moves its id to the inserted paragraph", () => {
    const aliases = new AliasMap();
    const tracker = new ChangeTracker();
    const anchor = aliases.aliasFor("G1", "p");
    tracker.agentSaw(["G1"], 100);

    // Word: the anchor's text now has G9; the new paragraph after it took G1.
    expect(followMoves(aliases, tracker, [{ alias: anchor, before: "G1", after: "G9" }])).toEqual(["G9"]);
    expect(aliases.guidFor(anchor)).toBe("G9");
    expect(aliases.aliasFor("G1", "p")).not.toBe(anchor);
    expect(tracker.isStale("G9")).toBe(false);
  });

  it("carries the user's pending edit over, so the stale check still holds", () => {
    const aliases = new AliasMap();
    const tracker = new ChangeTracker();
    const anchor = aliases.aliasFor("G1", "p");
    tracker.agentSaw(["G1"], 100);
    tracker.userEdited(["G1"], 200);
    followMoves(aliases, tracker, [{ alias: anchor, before: "G1", after: "G9" }]);
    expect(tracker.isStale("G9")).toBe(true);
  });

  it("does nothing when the id didn't change or the alias already moved on", () => {
    const aliases = new AliasMap();
    const tracker = new ChangeTracker();
    const a = aliases.aliasFor("G1", "p");
    const b = aliases.aliasFor("G2", "p");
    aliases.rebind(b, "G3");
    expect(
      followMoves(aliases, tracker, [
        { alias: a, before: "G1", after: "G1" },
        { alias: b, before: "G2", after: "G4" },
      ]),
    ).toEqual([]);
    expect(aliases.guidFor(a)).toBe("G1");
    expect(aliases.guidFor(b)).toBe("G3");
  });
});
