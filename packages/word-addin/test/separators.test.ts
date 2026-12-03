import { describe, expect, it } from "vitest";
import { keepBetweenTables } from "../src/word/separators.js";

describe("keepBetweenTables", () => {
  it("keeps the only paragraph between two tables", () => {
    expect(keepBetweenTables([{ alias: "p5", kind: "p", prev: "t1", next: "t2" }])).toEqual(["p5"]);
  });

  it("keeps the last paragraph of a run of deleted blocks between two tables", () => {
    const run = [
      { alias: "p5", kind: "p" as const, prev: "t1", next: "p6" },
      { alias: "p6", kind: "p" as const, prev: "p5", next: "t2" },
    ];
    expect(keepBetweenTables(run)).toEqual(["p6"]);
    expect(keepBetweenTables([...run].reverse())).toEqual(["p6"]);
  });

  it("deletes freely when no table would touch another", () => {
    expect(keepBetweenTables([{ alias: "p5", kind: "p", prev: "p4", next: "t2" }])).toEqual([]);
    expect(keepBetweenTables([{ alias: "p5", kind: "p", prev: "t1" }])).toEqual([]);
    expect(
      keepBetweenTables([
        { alias: "p5", kind: "p", prev: "t1", next: "p6" },
        { alias: "p7", kind: "p", prev: "p6", next: "t2" },
      ]),
    ).toEqual([]);
  });

  it("keeps a paragraph when deleting a table and its paragraphs between two tables", () => {
    expect(
      keepBetweenTables([
        { alias: "p5", kind: "p", prev: "t1", next: "t2" },
        { alias: "t2", kind: "t", prev: "p5", next: "p6" },
        { alias: "p6", kind: "p", prev: "t2", next: "t3" },
      ]),
    ).toEqual(["p6"]);
  });
});
