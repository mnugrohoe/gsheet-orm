import {
  moveColumnRequests
} from "./chunk-4CIF6URE.js";

// src/testing.ts
var MemoryDriver = class {
  kind;
  dateFormat;
  header = [];
  rows = [];
  constructor(opts = {}) {
    this.kind = opts.kind ?? "sheet";
    this.dateFormat = this.kind === "table" ? "serial" : "iso";
    this.header = opts.header ?? [];
    this.rows = opts.rows ?? [];
  }
  async currentHeader() {
    return [...this.header];
  }
  async init(columns, { migrate }) {
    const missing = columns.map((c) => c.name).filter((n) => !this.header.includes(n));
    if (missing.length && migrate) this.header = [...this.header, ...missing];
    return [...this.header];
  }
  /** Moves columns and their cells, like a column move in Sheets. */
  async arrange(order) {
    const { header, from } = moveColumnRequests(0, 0, this.header, order);
    this.rows = this.rows.map((row) => from.map((j) => row[j] ?? ""));
    this.header = header;
    return [...header];
  }
  async read() {
    return this.rows.map((values, i) => ({
      rowNum: i + 2,
      values: [...values]
    }));
  }
  async append(rows) {
    this.rows.push(...rows.map((r) => [...r]));
  }
  /** Writes only the defined cells, like the real drivers. */
  async update(rows) {
    for (const { rowNum, values } of rows) {
      const row = [...this.rows[rowNum - 2] ?? []];
      values.forEach((v, i) => {
        if (v !== void 0) row[i] = v;
      });
      this.rows[rowNum - 2] = row;
    }
  }
  async remove(rowNums) {
    for (const n of [...rowNums].sort((a, b) => b - a))
      this.rows.splice(n - 2, 1);
  }
};
export {
  MemoryDriver
};
//# sourceMappingURL=testing.js.map