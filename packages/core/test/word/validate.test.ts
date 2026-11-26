import { describe, expect, it } from "vitest";
import type { Op, StyleInfo } from "../../src/hosts/word/model.js";
import { validateBatch } from "../../src/hosts/word/validate.js";

const STYLES: StyleInfo[] = [
  { name: "Normal", builtIn: true, type: "paragraph" },
  { name: "Título 1", builtIn: true, type: "paragraph" },
  { name: "Nota", builtIn: false, type: "paragraph" },
  { name: "Nota al pie", builtIn: true, type: "paragraph" },
];

function codeOf(fn: () => void): string | undefined {
  try {
    fn();
    return undefined;
  } catch (e) {
    return (e as { code?: string }).code;
  }
}

describe("validateBatch", () => {
  it("rejects a style that does not exist, naming it and suggesting close matches", () => {
    const ops: Op[] = [{ op: "update", id: "p1", style: "Notas" }];
    let err: { code?: string; details?: { style?: string; suggestions?: string[]; op?: number } } = {};
    try {
      validateBatch(ops, STYLES);
    } catch (e) {
      err = e as typeof err;
    }
    expect(err.code).toBe("STYLE_NOT_FOUND");
    expect(err.details?.style).toBe("Notas");
    expect(err.details?.op).toBe(0);
    expect(err.details?.suggestions).toContain("Nota");
  });

  it("accepts a style by its local name, case-insensitively", () => {
    const ops: Op[] = [{ op: "update", id: "p1", style: "título 1" }];
    expect(codeOf(() => validateBatch(ops, STYLES))).toBeUndefined();
  });

  it("accepts a built-in style id even if the local name differs", () => {
    const ops: Op[] = [
      { op: "insert", position: "end", blocks: [{ type: "paragraph", style: "Heading1", text: "x" }] },
    ];
    expect(codeOf(() => validateBatch(ops, STYLES))).toBeUndefined();
  });

  it("checks styles inside inserted blocks and table styles", () => {
    const ops: Op[] = [
      {
        op: "insert",
        position: "after",
        anchor: "p3",
        blocks: [{ type: "table", style: "Tabla Inventada", rows: [[{ text: "a" }]] }],
      },
    ];
    expect(codeOf(() => validateBatch(ops, STYLES))).toBe("STYLE_NOT_FOUND");
  });

  it("requires an anchor for before/after inserts", () => {
    const ops: Op[] = [{ op: "insert", position: "after", blocks: [{ type: "paragraph", text: "x" }] }];
    expect(codeOf(() => validateBatch(ops, STYLES))).toBe("INVALID_OP");
  });

  it("rejects an anchor on start/end inserts", () => {
    const ops: Op[] = [
      { op: "insert", position: "end", anchor: "p1", blocks: [{ type: "paragraph", text: "x" }] },
    ];
    expect(codeOf(() => validateBatch(ops, STYLES))).toBe("INVALID_OP");
  });

  it("rejects an update that changes nothing", () => {
    expect(codeOf(() => validateBatch([{ op: "update", id: "p1" }], STYLES))).toBe("INVALID_OP");
  });

  it("requires either ids or a from/to range on delete", () => {
    expect(codeOf(() => validateBatch([{ op: "delete" }], STYLES))).toBe("INVALID_OP");
    expect(codeOf(() => validateBatch([{ op: "delete", from: "p1" }], STYLES))).toBe("INVALID_OP");
    expect(codeOf(() => validateBatch([{ op: "delete", ids: ["p1"], from: "p1", to: "p2" }], STYLES))).toBe(
      "INVALID_OP",
    );
    expect(codeOf(() => validateBatch([{ op: "delete", from: "p1", to: "p4" }], STYLES))).toBeUndefined();
  });

  it("requires a table id on update_table", () => {
    const op: Op = { op: "update_table", id: "p3", cells: [{ row: 0, col: 0, text: "x" }] };
    expect(codeOf(() => validateBatch([op], STYLES))).toBe("INVALID_OP");
    expect(codeOf(() => validateBatch([{ ...op, id: "t3" }], STYLES))).toBeUndefined();
  });

  it("rejects update_table cells that name the same cell twice", () => {
    const op: Op = {
      op: "update_table",
      id: "t1",
      cells: [
        { row: 1, col: 2, text: "a" },
        { row: 1, col: 2, text: "b" },
      ],
    };
    expect(codeOf(() => validateBatch([op], STYLES))).toBe("INVALID_OP");
  });

  it("checks character styles inside update_table cells", () => {
    const op: Op = { op: "update_table", id: "t1", rows: [[{ runs: [{ text: "x", char_style: "Inexistente" }] }]] };
    expect(codeOf(() => validateBatch([op], STYLES))).toBe("STYLE_NOT_FOUND");
  });
});
