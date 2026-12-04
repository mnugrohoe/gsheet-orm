import type { FieldType } from "../types.js";

export type Cell = string | number | boolean | null;
export type DateFormat = "serial" | "iso";

export interface ColumnSpec {
  name: string;
  type: FieldType;
  enum?: readonly string[];
}

/**
 * One row to update. `values` follows the header order. A cell that is `undefined` (or past the end
 * of the array) is left untouched in the sheet, so formulas and columns the model does not own survive.
 * `null` clears the cell.
 */
export interface RowUpdate {
  rowNum: number;
  values: (Cell | undefined)[];
}

/** Contiguous runs of cells to write in one row: `start` is the 0-based column offset. */
export function cellRuns(values: (Cell | undefined)[]): { start: number; cells: Cell[] }[] {
  const runs: { start: number; cells: Cell[] }[] = [];
  let current: { start: number; cells: Cell[] } | undefined;
  values.forEach((v, i) => {
    if (v === undefined) {
      current = undefined;
      return;
    }
    if (!current) runs.push((current = { start: i, cells: [] }));
    current.cells.push(v);
  });
  return runs;
}

export interface RawRow {
  /** 1-based row number in the spreadsheet. */
  rowNum: number;
  values: unknown[];
}

/** Storage backend for one model: a Sheets Table, a plain tab, or an in-memory fake. */
export interface Driver {
  readonly kind: "table" | "sheet";
  /** How Date values are written. Tables use real date serials, plain tabs use ISO strings. */
  readonly dateFormat: DateFormat;
  /** Locate or create the storage, make sure all columns exist, return the header (column order). */
  init(columns: ColumnSpec[], opts: { migrate: boolean }): Promise<string[]>;
  /** All data rows (header and footer excluded). May include blank rows. */
  read(): Promise<RawRow[]>;
  append(rows: Cell[][]): Promise<void>;
  /** Writes only the given cells of each row. See `RowUpdate`. */
  update(rows: RowUpdate[]): Promise<void>;
  remove(rowNums: number[]): Promise<void>;
}
