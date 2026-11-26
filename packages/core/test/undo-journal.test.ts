import { describe, expect, it } from "vitest";
import { UndoJournal } from "../src/kernel/undo-journal.js";

describe("UndoJournal", () => {
  it("returns batches last-in first-out", () => {
    const j = new UndoJournal<string>();
    j.push("b1", "r1");
    j.push("b2", "r2");
    expect(j.peek()).toEqual({ batchId: "b2", record: "r2" });
    j.pop();
    expect(j.peek()).toEqual({ batchId: "b1", record: "r1" });
  });

  it("drops the oldest batch beyond the maximum depth", () => {
    const j = new UndoJournal<string>(2);
    j.push("b1", "r1");
    j.push("b2", "r2");
    j.push("b3", "r3");
    expect(j.size).toBe(2);
    j.pop();
    j.pop();
    expect(() => j.peek()).toThrowError(expect.objectContaining({ code: "UNDO_UNAVAILABLE" }));
  });

  it("an empty journal reports UNDO_UNAVAILABLE", () => {
    const j = new UndoJournal<string>();
    expect(() => j.peek()).toThrowError(expect.objectContaining({ code: "UNDO_UNAVAILABLE" }));
  });

  it("a barrier blocks earlier batches and names its reason", () => {
    const j = new UndoJournal<string>();
    j.push("b1", "r1");
    j.barrier("run_officejs");
    let err: unknown;
    try {
      j.peek();
    } catch (e) {
      err = e;
    }
    expect(err).toMatchObject({ code: "UNDO_UNAVAILABLE" });
    expect(String((err as Error).message)).toContain("run_officejs");
  });

  it("batches pushed after a barrier can be undone", () => {
    const j = new UndoJournal<string>();
    j.push("b1", "r1");
    j.barrier("run_officejs");
    j.push("b2", "r2");
    expect(j.peek().batchId).toBe("b2");
  });
});
