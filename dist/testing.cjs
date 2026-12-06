"use strict";
var __defProp = Object.defineProperty;
var __getOwnPropDesc = Object.getOwnPropertyDescriptor;
var __getOwnPropNames = Object.getOwnPropertyNames;
var __hasOwnProp = Object.prototype.hasOwnProperty;
var __export = (target, all) => {
  for (var name in all)
    __defProp(target, name, { get: all[name], enumerable: true });
};
var __copyProps = (to, from, except, desc) => {
  if (from && typeof from === "object" || typeof from === "function") {
    for (let key of __getOwnPropNames(from))
      if (!__hasOwnProp.call(to, key) && key !== except)
        __defProp(to, key, { get: () => from[key], enumerable: !(desc = __getOwnPropDesc(from, key)) || desc.enumerable });
  }
  return to;
};
var __toCommonJS = (mod) => __copyProps(__defProp({}, "__esModule", { value: true }), mod);

// src/testing.ts
var testing_exports = {};
__export(testing_exports, {
  MemoryDriver: () => MemoryDriver
});
module.exports = __toCommonJS(testing_exports);

// src/drivers/arrange.ts
function moveColumnRequests(sheetId, startColumnIndex, header, order) {
  const named = order.filter((n, i) => header.includes(n) && order.indexOf(n) === i);
  const rest = header.filter((n) => n && !named.includes(n));
  const blanks = header.filter((n) => !n);
  const target = [...named, ...rest, ...blanks];
  const current = [...header];
  const from = header.map((_, i) => i);
  const requests = [];
  for (let i = 0; i < target.length; i++) {
    if (!target[i]) break;
    const j = current.indexOf(target[i], i);
    if (j === i) continue;
    requests.push({
      moveDimension: {
        source: { sheetId, dimension: "COLUMNS", startIndex: startColumnIndex + j, endIndex: startColumnIndex + j + 1 },
        destinationIndex: startColumnIndex + i
      }
    });
    current.splice(i, 0, ...current.splice(j, 1));
    from.splice(i, 0, ...from.splice(j, 1));
  }
  return { requests, header: current, from };
}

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
// Annotate the CommonJS export names for ESM import in node:
0 && (module.exports = {
  MemoryDriver
});
//# sourceMappingURL=testing.cjs.map