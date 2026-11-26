import { describe, expect, it } from "vitest";
import { ChangeTracker } from "../src/kernel/change-tracker.js";

describe("ChangeTracker", () => {
  it("a block the user edited after the agent saw it is stale", () => {
    const t = new ChangeTracker();
    t.agentSaw(["g1"], 100);
    t.userEdited(["g1"], 200);
    expect(t.isStale("g1")).toBe(true);
  });

  it("a block the agent saw again after the user edit is not stale", () => {
    const t = new ChangeTracker();
    t.userEdited(["g1"], 200);
    t.agentSaw(["g1"], 300);
    expect(t.isStale("g1")).toBe(false);
  });

  it("an untouched block is never stale", () => {
    const t = new ChangeTracker();
    t.agentSaw(["g1"], 100);
    expect(t.isStale("g1")).toBe(false);
    expect(t.isStale("unknown")).toBe(false);
  });

  it("editedSince compares against a batch timestamp", () => {
    const t = new ChangeTracker();
    t.userEdited(["g1"], 500);
    expect(t.editedSince("g1", 400)).toBe(true);
    expect(t.editedSince("g1", 600)).toBe(false);
  });

  it("tracks the latest user activity from edits and selection changes", () => {
    const t = new ChangeTracker();
    t.userActivity(50);
    t.userEdited(["g1"], 40);
    expect(t.lastUserActivity()).toBe(50);
    t.userDeleted(["g2"], 90);
    expect(t.lastUserActivity()).toBe(90);
  });

  it("moved carries a block's history over to its new id", () => {
    const t = new ChangeTracker();
    t.agentSaw(["old"], 100);
    t.userEdited(["old"], 200);
    t.moved("old", "new");
    expect(t.isStale("new")).toBe(true);
    expect(t.editedSince("new", 150)).toBe(true);
    expect(t.isStale("old")).toBe(false);
    t.agentSaw(["new"], 300);
    expect(t.isStale("new")).toBe(false);
  });

  it("moved on a block with no history leaves the new id unseen and unedited", () => {
    const t = new ChangeTracker();
    t.moved("old", "new");
    expect(t.isStale("new")).toBe(false);
    expect(t.editedSince("new", 0)).toBe(false);
  });

  it("lastSeen returns when the agent last saw a block", () => {
    const t = new ChangeTracker();
    expect(t.lastSeen("g1")).toBeUndefined();
    t.agentSaw(["g1"], 100);
    t.agentSaw(["g1"], 250);
    expect(t.lastSeen("g1")).toBe(250);
  });
});
