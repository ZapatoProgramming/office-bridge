import { describe, expect, it } from "vitest";
import { planTableUpdate } from "../src/word/table-plan.js";

const CURRENT = [
  ["Modelo", "MAE"],
  ["A", "10"],
  ["B", "12"],
];

describe("planTableUpdate", () => {
  it("writes only the cells whose text changed when given the whole table", () => {
    const plan = planTableUpdate(CURRENT, {
      rows: [
        [{ text: "Modelo" }, { text: "MAE" }],
        [{ text: "A" }, { text: "9" }],
        [{ text: "B" }, { text: "12" }],
      ],
    });
    expect(plan).toMatchObject({ addRows: 0, deleteRows: 0, addCols: 0, deleteCols: 0 });
    expect(plan.writes).toEqual([{ row: 1, col: 1, cell: { text: "9" } }]);
  });

  it("always writes formatted content, and fill or align without touching the text", () => {
    const plan = planTableUpdate(CURRENT, {
      rows: [
        [{ md: "**Modelo**" }, { text: "MAE", fill: "#EEEEEE" }],
        [{ text: "A" }, {}],
        [{ text: "B" }, { text: "12" }],
      ],
    });
    expect(plan.writes).toEqual([
      { row: 0, col: 0, cell: { md: "**Modelo**" } },
      { row: 0, col: 1, cell: { fill: "#EEEEEE" } },
    ]);
  });

  it("adds rows and columns at the end and fills the new cells", () => {
    const plan = planTableUpdate(CURRENT, {
      rows: [
        [{ text: "Modelo" }, { text: "MAE" }, { text: "RMSE" }],
        [{ text: "A" }, { text: "10" }, { text: "14" }],
        [{ text: "B" }, { text: "12" }],
        [{ text: "C" }, { text: "11" }, { text: "13" }],
      ],
    });
    expect(plan).toMatchObject({ rows: 4, cols: 3, addRows: 1, deleteRows: 0, addCols: 1, deleteCols: 0 });
    expect(plan.writes.map((w) => [w.row, w.col])).toEqual([
      [0, 2],
      [1, 2],
      [3, 0],
      [3, 1],
      [3, 2],
    ]);
  });

  it("removes rows and columns from the end", () => {
    const plan = planTableUpdate(CURRENT, { rows: [[{ text: "Modelo" }], [{ text: "A" }]] });
    expect(plan).toMatchObject({ rows: 2, cols: 1, addRows: 0, deleteRows: 1, addCols: 0, deleteCols: 1, writes: [] });
  });

  it("edits single cells, skipping one whose text is already that", () => {
    const plan = planTableUpdate(CURRENT, {
      cells: [
        { row: 2, col: 1, text: "13" },
        { row: 1, col: 0, text: "A" },
      ],
    });
    expect(plan.writes).toEqual([{ row: 2, col: 1, cell: { text: "13" } }]);
    expect(plan).toMatchObject({ addRows: 0, deleteRows: 0 });
  });

  it("rejects a cell outside the table, naming its size", () => {
    expect(() => planTableUpdate(CURRENT, { cells: [{ row: 3, col: 0, text: "x" }] })).toThrow(/3 rows × 2 columns/);
  });
});
