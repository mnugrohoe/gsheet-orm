import type {
  Cell,
  ColumnSpec,
  DateFormat,
  Driver,
  RawRow,
  RowUpdate,
} from "./drivers/driver.js";
import { moveColumnRequests } from "./drivers/arrange.js";

/**
 * In-memory driver for unit-testing code that uses gsheet-orm without touching Google.
 *
 *   const User = db.model("users", schema, { driver: new MemoryDriver() });
 */
export class MemoryDriver implements Driver {
  readonly kind: "table" | "sheet";
  readonly dateFormat: DateFormat;
  header: string[] = [];
  rows: unknown[][] = [];

  constructor(
    opts: {
      kind?: "table" | "sheet";
      header?: string[];
      rows?: unknown[][];
    } = {},
  ) {
    this.kind = opts.kind ?? "sheet";
    this.dateFormat = this.kind === "table" ? "serial" : "iso";
    this.header = opts.header ?? [];
    this.rows = opts.rows ?? [];
  }

  async currentHeader(): Promise<string[] | null> {
    return [...this.header];
  }

  async init(
    columns: ColumnSpec[],
    { migrate }: { migrate: boolean },
  ): Promise<string[]> {
    const missing = columns
      .map((c) => c.name)
      .filter((n) => !this.header.includes(n));
    if (missing.length && migrate) this.header = [...this.header, ...missing];
    return [...this.header];
  }

  /** Moves columns and their cells, like a column move in Sheets. */
  async arrange(order: string[]): Promise<string[]> {
    const { header, from } = moveColumnRequests(0, 0, this.header, order);
    this.rows = this.rows.map((row) => from.map((j) => row[j] ?? ""));
    this.header = header;
    return [...header];
  }

  async read(): Promise<RawRow[]> {
    return this.rows.map((values, i) => ({
      rowNum: i + 2,
      values: [...values],
    }));
  }

  async append(rows: Cell[][]): Promise<void> {
    this.rows.push(...rows.map((r) => [...r]));
  }

  /** Writes only the defined cells, like the real drivers. */
  async update(rows: RowUpdate[]): Promise<void> {
    for (const { rowNum, values } of rows) {
      const row = [...(this.rows[rowNum - 2] ?? [])];
      values.forEach((v, i) => {
        if (v !== undefined) row[i] = v;
      });
      this.rows[rowNum - 2] = row;
    }
  }

  async remove(rowNums: number[]): Promise<void> {
    for (const n of [...rowNums].sort((a, b) => b - a))
      this.rows.splice(n - 2, 1);
  }
}
