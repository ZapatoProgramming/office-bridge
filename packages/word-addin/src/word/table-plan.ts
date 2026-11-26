import { BridgeError, type Cell, type CellEdit } from "@office-bridge/core";

export interface TablePlan {
  rows: number;
  cols: number;
  addRows: number;
  deleteRows: number;
  addCols: number;
  deleteCols: number;
  /** Cells to change, in row order. A cell without text/runs/md only changes fill or align. */
  writes: { row: number; col: number; cell: Cell }[];
}

const hasContent = (c: Cell) => c.text !== undefined || c.runs !== undefined || c.md !== undefined;

/** Pure: what update_table does to a table whose cell texts are `current`. */
export function planTableUpdate(current: readonly (readonly string[])[], change: { rows?: readonly (readonly Cell[])[]; cells?: readonly CellEdit[] }): TablePlan {
  const curRows = current.length;
  const curCols = Math.max(0, ...current.map((r) => r.length));
  const existing = (r: number, c: number) => (r < curRows && c < curCols ? (current[r]?.[c] ?? "") : undefined);

  // Plain text that matches what's there is left alone, so the cell keeps its formatting.
  const write = (row: number, col: number, cell: Cell): TablePlan["writes"][number] | undefined => {
    const { fill, align, ...content } = cell;
    const keepText = !hasContent(cell) || (cell.text !== undefined && cell.text === existing(row, col));
    const out: Cell = keepText ? {} : { ...content };
    if (fill !== undefined) out.fill = fill;
    if (align !== undefined) out.align = align;
    if (keepText && fill === undefined && align === undefined) return undefined;
    return { row, col, cell: out };
  };

  if (change.cells) {
    const writes: TablePlan["writes"] = [];
    for (const { row, col, ...cell } of change.cells) {
      if (row >= curRows || col >= curCols) {
        throw new BridgeError("INVALID_OP", `Cell ${row},${col} is outside the table (${curRows} rows × ${curCols} columns).`, {
          hint: "Rows and columns count from 0. To add rows or columns, pass the whole table as rows.",
        });
      }
      const w = write(row, col, cell);
      if (w) writes.push(w);
    }
    writes.sort((a, b) => a.row - b.row || a.col - b.col);
    return { rows: curRows, cols: curCols, addRows: 0, deleteRows: 0, addCols: 0, deleteCols: 0, writes };
  }

  const rows = change.rows ?? [];
  const cols = Math.max(...rows.map((r) => r.length));
  const writes: TablePlan["writes"] = [];
  rows.forEach((row, r) => {
    for (let c = 0; c < cols; c++) {
      const cell = row[c] ?? {};
      const w = existing(r, c) === undefined ? writeNew(r, c, cell) : write(r, c, cell);
      if (w) writes.push(w);
    }
  });
  return {
    rows: rows.length,
    cols,
    addRows: Math.max(0, rows.length - curRows),
    deleteRows: Math.max(0, curRows - rows.length),
    addCols: Math.max(0, cols - curCols),
    deleteCols: Math.max(0, curCols - cols),
    writes,
  };
}

/** A cell the resize adds starts empty: write what isn't empty. */
function writeNew(row: number, col: number, cell: Cell): TablePlan["writes"][number] | undefined {
  const { fill, align, ...content } = cell;
  const out: Cell = hasContent(cell) && plain(cell) !== "" ? { ...content } : {};
  if (fill !== undefined) out.fill = fill;
  if (align !== undefined) out.align = align;
  return Object.keys(out).length ? { row, col, cell: out } : undefined;
}

function plain(c: Cell): string {
  return c.text ?? c.md ?? (c.runs ?? []).map((r) => r.text).join("");
}
