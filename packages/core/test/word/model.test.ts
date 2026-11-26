import { describe, expect, it } from "vitest";
import { ApplyEditsInput, Container, ReadDocumentInput, WriteBlock } from "../../src/hosts/word/model.js";

describe("Word model schemas", () => {
  it("rejects a block with two content forms", () => {
    const r = WriteBlock.safeParse({ type: "paragraph", text: "a", md: "b" });
    expect(r.success).toBe(false);
  });

  it("rejects a paragraph with no content", () => {
    expect(WriteBlock.safeParse({ type: "paragraph" }).success).toBe(false);
  });

  it("accepts an empty table cell but not a cell with two content forms", () => {
    expect(WriteBlock.safeParse({ type: "table", rows: [[{}, { text: "x" }]] }).success).toBe(true);
    expect(WriteBlock.safeParse({ type: "table", rows: [[{ text: "x", md: "y" }]] }).success).toBe(false);
  });

  it("rejects heading levels outside 1-9", () => {
    expect(WriteBlock.safeParse({ type: "heading", level: 0, text: "x" }).success).toBe(false);
    expect(WriteBlock.safeParse({ type: "heading", level: 10, text: "x" }).success).toBe(false);
    expect(WriteBlock.safeParse({ type: "heading", level: 9, text: "x" }).success).toBe(true);
  });

  it("requires alt_text on images", () => {
    expect(WriteBlock.safeParse({ type: "image", source: { path: "/a.png" } }).success).toBe(false);
    expect(WriteBlock.safeParse({ type: "image", source: { path: "/a.png" }, alt_text: "Logo" }).success).toBe(true);
  });

  it("fills ApplyEditsInput defaults", () => {
    const v = ApplyEditsInput.parse({ ops: [{ op: "delete", ids: ["p1"] }] });
    expect(v.follow).toBe(true);
    expect(v.on_error).toBe("rollback");
  });

  it("rejects an empty batch", () => {
    expect(ApplyEditsInput.safeParse({ ops: [] }).success).toBe(false);
  });

  it("fills ReadDocumentInput defaults", () => {
    const v = ReadDocumentInput.parse({});
    expect(v).toMatchObject({ container: "body", detail: "text", limit: 200 });
  });

  it("validates container names", () => {
    expect(Container.safeParse("body").success).toBe(true);
    expect(Container.safeParse("header:2:first").success).toBe(true);
    expect(Container.safeParse("footer:1:even").success).toBe(true);
    expect(Container.safeParse("header:first").success).toBe(false);
    expect(Container.safeParse("sidebar").success).toBe(false);
  });

  it("parses update_table with either rows or cells, never both or neither", () => {
    const ok = (op: unknown) => ApplyEditsInput.safeParse({ ops: [op] }).success;
    expect(ok({ op: "update_table", id: "t1", rows: [[{ text: "a" }, {}]] })).toBe(true);
    expect(ok({ op: "update_table", id: "t1", cells: [{ row: 0, col: 1, md: "**b**", fill: "#FFEEDD" }] })).toBe(true);
    expect(ok({ op: "update_table", id: "t1", rows: [[{ text: "a" }]], cells: [{ row: 0, col: 0, text: "b" }] })).toBe(false);
    expect(ok({ op: "update_table", id: "t1" })).toBe(false);
  });

  it("rejects update_table cells with a negative position or two content forms", () => {
    const ok = (cell: unknown) => ApplyEditsInput.safeParse({ ops: [{ op: "update_table", id: "t1", cells: [cell] }] }).success;
    expect(ok({ row: -1, col: 0, text: "x" })).toBe(false);
    expect(ok({ row: 0, col: 0, text: "x", md: "y" })).toBe(false);
    expect(ok({ row: 0, col: 0, align: "center" })).toBe(true);
  });
});
