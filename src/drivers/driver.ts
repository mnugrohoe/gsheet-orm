import type { FieldType } from "../types.js";

/**
 * A formula to write with the spreadsheet's own parsing (USER_ENTERED). `{{col:N}}` in it is replaced
 * by the cell of header column N in the row being written, for example `E7`.
 */
export interface FormulaCell {
  formula: string;
}

export type Cell = string | number | boolean | null | FormulaCell;

export const isFormula = (c: unknown): c is FormulaCell =>
  typeof c === "object" && c !== null && typeof (c as FormulaCell).formula === "string";

/** Replaces `{{col:N}}` with the A1 cell of header column N in row `rowNum`. */
export function renderFormula(template: string, rowNum: number, letterOf: (index: number) => string): string {
  return template.replace(/\{\{col:(\d+)\}\}/g, (_, i) => `${letterOf(Number(i))}${rowNum}`);
}

/**
 * Splits row updates into ranges: plain values (written RAW, never parsed) and formulas
 * (written USER_ENTERED, one cell each). `colOffset` is the 0-based sheet column of header column 0.
 */
export function valueRanges(
  q: string,
  rows: RowUpdate[],
  width: number,
  colOffset: number,
  colLetter: (n: number) => string,
): { raw: { range: string; values: unknown[][] }[]; formulas: { range: string; values: unknown[][] }[] } {
  const raw: { range: string; values: unknown[][] }[] = [];
  const formulas: { range: string; values: unknown[][] }[] = [];
  for (const { rowNum, values } of rows) {
    const cells = values.slice(0, width);
    for (const { start, cells: run } of cellRuns(cells.map((c) => (isFormula(c) ? undefined : c)))) {
      const from = colOffset + start + 1;
      raw.push({
        range: `${q}!${colLetter(from)}${rowNum}:${colLetter(from + run.length - 1)}${rowNum}`,
        values: [run.map((c) => c ?? "")],
      });
    }
    cells.forEach((c, i) => {
      if (!isFormula(c)) return;
      const cell = `${colLetter(colOffset + i + 1)}${rowNum}`;
      formulas.push({
        range: `${q}!${cell}`,
        values: [[renderFormula(c.formula, rowNum, (n) => colLetter(colOffset + n + 1))]],
      });
    });
  }
  return { raw, formulas };
}
export type DateFormat = "serial" | "iso";

export interface ColumnSpec {
  name: string;
  type: FieldType;
  enum?: readonly string[];
  dropdownFrom?: { table: string; column: string };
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
  /**
   * Optional: the range `read()` would fetch and how to turn its values into rows, so `db.readMany` can fetch the ranges of
   * many models in one request. `range` is null when there is nothing to fetch (a Table with no body rows).
   */
  readPlan?(): Promise<{ range: string | null; rows(values: unknown[][]): RawRow[] }>;
  append(rows: Cell[][]): Promise<void>;
  /** Writes only the given cells of each row. See `RowUpdate`. */
  update(rows: RowUpdate[]): Promise<void>;
  remove(rowNums: number[]): Promise<void>;
  /**
   * The header as it is now, without creating or changing anything; null when the Table or tab does
   * not exist. Used by `model.check()`. Optional, so drivers written before 0.7.0 still compile.
   */
  currentHeader?(): Promise<string[] | null>;
  /**
   * Moves the columns into `order` (names; columns not named keep their order after the named ones)
   * and returns the new header. Optional: used by `model.arrange()`.
   */
  arrange?(order: string[]): Promise<string[]>;
}
