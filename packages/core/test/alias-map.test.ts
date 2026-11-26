import { describe, expect, it } from "vitest";
import { AliasMap } from "../src/kernel/alias-map.js";

describe("AliasMap", () => {
  it("returns the same alias for the same guid", () => {
    const m = new AliasMap();
    const a = m.aliasFor("guid-1", "p");
    expect(m.aliasFor("guid-1", "p")).toBe(a);
    expect(a).toBe("p1");
  });

  it("numbers paragraphs and tables independently", () => {
    const m = new AliasMap();
    expect(m.aliasFor("g1", "p")).toBe("p1");
    expect(m.aliasFor("g2", "t")).toBe("t1");
    expect(m.aliasFor("g3", "p")).toBe("p2");
  });

  it("never reuses an alias after it is forgotten", () => {
    const m = new AliasMap();
    const first = m.aliasFor("g1", "p");
    m.forget(first);
    expect(m.guidFor(first)).toBeUndefined();
    expect(m.aliasFor("g2", "p")).toBe("p2");
  });

  it("rebind points an existing alias to a new guid", () => {
    const m = new AliasMap();
    const a = m.aliasFor("old", "p");
    m.rebind(a, "new");
    expect(m.guidFor(a)).toBe("new");
    expect(m.aliasFor("new", "p")).toBe(a);
    // the old guid no longer maps to the alias
    expect(m.aliasFor("old", "p")).not.toBe(a);
  });

  it("peek returns an existing alias without creating new ones", () => {
    const m = new AliasMap();
    expect(m.peek("g1", "p")).toBeUndefined();
    const a = m.aliasFor("g1", "p");
    expect(m.peek("g1", "p")).toBe(a);
    expect(m.peek("g1", "t")).toBeUndefined();
    expect(m.aliasFor("g2", "p")).toBe("p2");
  });

  it("rebinding onto a guid another alias holds leaves only the rebound alias on it", () => {
    // Word moved p1's guid to a new paragraph; p1 follows its text to a new guid, and the
    // block that now holds the old guid must not resolve through any alias but its own.
    const m = new AliasMap();
    const p1 = m.aliasFor("g1", "p");
    const p2 = m.aliasFor("g2", "p");
    m.rebind(p2, "g1");
    expect(m.guidFor(p2)).toBe("g1");
    expect(m.guidFor(p1)).toBeUndefined();
    expect(m.peek("g1", "p")).toBe(p2);
  });
});
