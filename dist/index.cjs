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

// src/index.ts
var src_exports = {};
__export(src_exports, {
  GSheetDB: () => GSheetDB,
  GSheetError: () => GSheetError,
  Model: () => Model,
  ShardedModel: () => ShardedModel,
  SheetDriver: () => SheetDriver,
  SheetsApi: () => SheetsApi,
  TableDriver: () => TableDriver,
  cellRuns: () => cellRuns,
  isFormula: () => isFormula,
  join: () => join,
  renderFormula: () => renderFormula,
  resolveDriver: () => resolveDriver
});
module.exports = __toCommonJS(src_exports);

// src/client.ts
var import_sheets = require("@googleapis/sheets");

// src/errors.ts
var GSheetError = class extends Error {
  code;
  constructor(code, message, options) {
    super(message, options);
    this.name = "GSheetError";
    this.code = code;
  }
};

// src/client.ts
var DEFAULT_TIMEOUT_MS = 6e4;
function isTimeout(err) {
  if (err?.code === "ETIMEDOUT") return false;
  return err?.name === "TimeoutError" || err?.name === "AbortError" || /\btimed? ?out\b|timeout of \d+/i.test(String(err?.message ?? ""));
}
var RETRYABLE = /* @__PURE__ */ new Set([408, 429, 500, 502, 503, 504]);
function statusOf(err) {
  const s = err?.response?.status ?? err?.status ?? err?.code;
  return typeof s === "number" ? s : typeof s === "string" && /^\d+$/.test(s) ? Number(s) : void 0;
}
function retryDelay(status, err, attempt, baseDelayMs) {
  const jitter = 0.75 + Math.random() * 0.5;
  if (status === 429) {
    const header = err?.response?.headers?.["retry-after"];
    const seconds = Number(header);
    if (header != null && Number.isFinite(seconds) && seconds >= 0) return seconds * 1e3;
    return Math.min(3e4, baseDelayMs * 10 * 2 ** attempt) * jitter;
  }
  return baseDelayMs * 2 ** attempt * jitter;
}
function lazySheets(opts) {
  let api;
  return () => {
    if (api) return api;
    let authClient = opts.auth;
    if (!authClient) {
      const email = opts.credentials?.clientEmail ?? process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL;
      const key = (opts.credentials?.privateKey ?? process.env.GOOGLE_PRIVATE_KEY ?? "").replace(/\\n/g, "\n");
      if (!email || !key) {
        throw new GSheetError(
          "CONFIG",
          "Missing Google credentials. Pass `credentials`/`auth`, or set GOOGLE_SERVICE_ACCOUNT_EMAIL and GOOGLE_PRIVATE_KEY."
        );
      }
      authClient = new import_sheets.auth.JWT({
        email,
        key,
        scopes: ["https://www.googleapis.com/auth/spreadsheets"]
      });
    }
    const timeout = opts.timeoutMs === false ? void 0 : opts.timeoutMs ?? DEFAULT_TIMEOUT_MS;
    api = (0, import_sheets.sheets)({ version: "v4", auth: authClient, ...timeout ? { timeout } : {} });
    return api;
  };
}
var toGridRange = (r, sheetId) => ({
  sheetId,
  startRowIndex: r?.startRowIndex ?? 0,
  endRowIndex: r?.endRowIndex ?? 0,
  startColumnIndex: r?.startColumnIndex ?? 0,
  endColumnIndex: r?.endColumnIndex ?? 0
});
var SheetsApi = class {
  spreadsheetId;
  getSheets;
  retries;
  baseDelayMs;
  onRequest;
  metaTtlMs;
  layout;
  constructor(opts, shared) {
    this.spreadsheetId = opts.spreadsheetId;
    this.getSheets = shared ?? lazySheets(opts);
    const r = opts.retry === false ? { retries: 0 } : opts.retry ?? {};
    this.retries = r.retries ?? 4;
    this.baseDelayMs = r.baseDelayMs ?? 500;
    this.onRequest = opts.onRequest;
    this.metaTtlMs = opts.metaTtlMs ?? 0;
  }
  report(method, kind, attempt, status, start) {
    if (!this.onRequest) return;
    try {
      this.onRequest({ spreadsheetId: this.spreadsheetId, method, kind, attempt, status, ms: Date.now() - start });
    } catch {
    }
  }
  get api() {
    return this.getSheets();
  }
  async call(method, kind, fn) {
    if (kind === "write") this.layout = void 0;
    for (let attempt = 0; ; attempt++) {
      const start = Date.now();
      try {
        const result = await fn();
        this.report(method, kind, attempt, 200, start);
        return result;
      } catch (err) {
        if (err instanceof GSheetError) throw err;
        this.report(method, kind, attempt, statusOf(err), start);
        if (isTimeout(err)) {
          throw new GSheetError("API", "Google Sheets did not answer in time; the request may still have been applied", {
            cause: err
          });
        }
        const status = statusOf(err);
        const network = ["ECONNRESET", "ETIMEDOUT", "EAI_AGAIN"].includes(err?.code);
        if (attempt < this.retries && (status && RETRYABLE.has(status) || network)) {
          const delay = retryDelay(status, err, attempt, this.baseDelayMs);
          await new Promise((res) => setTimeout(res, delay));
          continue;
        }
        const detail = err?.response?.data?.error?.message ?? err?.message ?? String(err);
        throw new GSheetError("API", `Google Sheets API error${status ? ` (${status})` : ""}: ${detail}`, { cause: err });
      }
    }
  }
  async listSheets() {
    const cached = this.layout;
    if (cached && (!cached.done || Date.now() - cached.at < this.metaTtlMs)) return structuredClone(await cached.value);
    const entry = { at: Date.now(), done: false, value: this.fetchSheets() };
    this.layout = entry;
    try {
      const value = await entry.value;
      entry.done = true;
      entry.at = Date.now();
      return structuredClone(value);
    } catch (err) {
      if (this.layout === entry) this.layout = void 0;
      throw err;
    }
  }
  async fetchSheets() {
    const res = await this.call(
      "listSheets",
      "read",
      () => this.api.spreadsheets.get({
        spreadsheetId: this.spreadsheetId,
        fields: "sheets(properties(sheetId,title,gridProperties(rowCount,columnCount)),tables)"
      })
    );
    return (res.data.sheets ?? []).map((s) => {
      const sheetId = s.properties?.sheetId ?? 0;
      const title = s.properties?.title ?? "";
      const rowCount = s.properties?.gridProperties?.rowCount ?? void 0;
      const columnCount = s.properties?.gridProperties?.columnCount ?? void 0;
      const tables = (s.tables ?? []).map((t) => ({
        tableId: t.tableId,
        name: t.name,
        sheetTitle: title,
        range: toGridRange(t.range, sheetId),
        columnProperties: t.columnProperties ?? [],
        hasFooter: Boolean(t.rowsProperties?.footerColorStyle),
        gridRows: rowCount,
        gridColumns: columnCount
      }));
      return { sheetId, title, tables, rowCount, columnCount };
    });
  }
  async batchUpdate(requests) {
    const res = await this.call(
      "batchUpdate",
      "write",
      () => this.api.spreadsheets.batchUpdate({
        spreadsheetId: this.spreadsheetId,
        requestBody: { requests }
      })
    );
    return res.data;
  }
  async getValues(range) {
    const res = await this.call(
      "getValues",
      "read",
      () => this.api.spreadsheets.values.get({
        spreadsheetId: this.spreadsheetId,
        range,
        valueRenderOption: "UNFORMATTED_VALUE"
      })
    );
    return res.data.values ?? [];
  }
  /** Many ranges in one read request: one array of rows per range, in the order asked. */
  async batchGetValues(ranges) {
    if (!ranges.length) return [];
    const res = await this.call(
      "batchGetValues",
      "read",
      () => this.api.spreadsheets.values.batchGet({
        spreadsheetId: this.spreadsheetId,
        ranges,
        valueRenderOption: "UNFORMATTED_VALUE"
      })
    );
    const found = res.data.valueRanges ?? [];
    return ranges.map((_, i) => found[i]?.values ?? []);
  }
  async updateValues(range, values) {
    await this.call(
      "updateValues",
      "write",
      () => this.api.spreadsheets.values.update({
        spreadsheetId: this.spreadsheetId,
        range,
        valueInputOption: "RAW",
        requestBody: { values }
      })
    );
  }
  async batchUpdateValues(data, input = "RAW") {
    if (!data.length) return;
    await this.call(
      "batchUpdateValues",
      "write",
      () => this.api.spreadsheets.values.batchUpdate({
        spreadsheetId: this.spreadsheetId,
        requestBody: { valueInputOption: input, data }
      })
    );
  }
  async formulaMask(range) {
    const res = await this.call(
      "formulaMask",
      "read",
      () => this.api.spreadsheets.get({
        spreadsheetId: this.spreadsheetId,
        ranges: [range],
        includeGridData: true,
        fields: "sheets(data(rowData(values(userEnteredValue(formulaValue)))))"
      })
    );
    const rows = res.data.sheets?.[0]?.data?.[0]?.rowData ?? [];
    return rows.map((r) => (r.values ?? []).map((v) => v?.userEnteredValue?.formulaValue != null));
  }
  /** Copies one tab, with its formats and charts, to the end of another spreadsheet (copyTo). */
  async copySheetTo(sheetId, destinationSpreadsheetId) {
    const res = await this.call(
      "copySheetTo",
      "write",
      () => this.api.spreadsheets.sheets.copyTo({
        spreadsheetId: this.spreadsheetId,
        sheetId,
        requestBody: { destinationSpreadsheetId }
      })
    );
    return { sheetId: res.data.sheetId ?? 0, title: res.data.title ?? "" };
  }
  /** The charts on each tab (id and position), by sheet id. */
  async listSheetCharts() {
    const res = await this.call(
      "listSheetCharts",
      "read",
      () => this.api.spreadsheets.get({ spreadsheetId: this.spreadsheetId, fields: "sheets(properties.sheetId,charts(chartId,position))" })
    );
    return new Map(
      (res.data.sheets ?? []).map((s) => [s.properties?.sheetId ?? 0, (s.charts ?? []).map((c) => ({ chartId: c.chartId, position: c.position }))])
    );
  }
  /** A range as typed: formulas as text (in the spreadsheet's locale), other cells as their values. */
  async getFormulas(range) {
    const res = await this.call(
      "getFormulas",
      "read",
      () => this.api.spreadsheets.values.get({ spreadsheetId: this.spreadsheetId, range, valueRenderOption: "FORMULA" })
    );
    return res.data.values ?? [];
  }
  /** One tab's properties, charts and pivot tables (with the cell each pivot table starts in). */
  async sheetDetails(title) {
    const res = await this.call(
      "sheetDetails",
      "read",
      () => this.api.spreadsheets.get({
        spreadsheetId: this.spreadsheetId,
        ranges: [quoteTitle(title)],
        includeGridData: true,
        fields: "sheets(properties,charts,data(startRow,startColumn,rowData(values(pivotTable))))"
      })
    );
    const s = res.data.sheets?.[0] ?? {};
    const pivots = [];
    for (const d of s.data ?? []) {
      (d.rowData ?? []).forEach(
        (r, i) => (r.values ?? []).forEach((v, j) => {
          if (v?.pivotTable) pivots.push({ row: (d.startRow ?? 0) + i, column: (d.startColumn ?? 0) + j, pivotTable: v.pivotTable });
        })
      );
    }
    return { properties: s.properties ?? {}, charts: s.charts ?? [], pivots };
  }
  async appendValues(range, values) {
    await this.call(
      "appendValues",
      "write",
      () => this.api.spreadsheets.values.append({
        spreadsheetId: this.spreadsheetId,
        range,
        valueInputOption: "RAW",
        insertDataOption: "INSERT_ROWS",
        requestBody: { values }
      })
    );
  }
};
var quoteTitle = (title) => `'${title.replace(/'/g, "''")}'`;

// src/a1.ts
function colLetter(n) {
  let s = "";
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}
var quoteSheet = (title) => `'${title.replace(/'/g, "''")}'`;

// src/copy.ts
var apply = (formula, replace) => (replace ?? []).reduce((f, [find, to]) => typeof find === "string" ? f.split(find).join(to) : f.replace(find, to), formula);
var GRID_KEYS = ["sheetId", "rowIndex", "columnIndex", "startRowIndex", "endRowIndex", "startColumnIndex", "endColumnIndex"];
var sheetOf = (o) => GRID_KEYS.some((k) => k in o) ? typeof o.sheetId === "number" ? o.sheetId : 0 : null;
function remapIds(value, ids) {
  if (Array.isArray(value)) return value.map((v) => remapIds(v, ids));
  if (value && typeof value === "object") {
    const out = {};
    for (const [k, v] of Object.entries(value)) out[k] = remapIds(v, ids);
    const id = sheetOf(out);
    if (id !== null && ids.has(id)) out.sheetId = ids.get(id);
    return out;
  }
  return value;
}
async function copySheets(src, dst, opts) {
  const wanted = opts.sheets.map((s) => typeof s === "string" ? { sheet: s, title: s } : { sheet: s.sheet, title: s.title ?? s.sheet });
  const [srcSheets, dstSheets] = await Promise.all([src.listSheets(), dst.listSheets()]);
  const ids = /* @__PURE__ */ new Map();
  const clashes = dstSheets.filter((d) => wanted.some((w) => w.title === d.title));
  if (clashes.length && !opts.overwrite) {
    throw new GSheetError("SCHEMA", `The destination already has ${clashes.map((c) => `"${c.title}"`).join(", ")}. Pass overwrite: true to replace.`);
  }
  for (const [from, to] of Object.entries(opts.sheetMap ?? {})) {
    const s = srcSheets.find((x) => x.title === from);
    const d = dstSheets.find((x) => x.title === to);
    if (!s) throw new GSheetError("SCHEMA", `sheetMap: the source has no tab "${from}"`);
    if (!d) throw new GSheetError("SCHEMA", `sheetMap: the destination has no tab "${to}"`);
    ids.set(s.sheetId, d.sheetId);
  }
  const copies = [];
  for (const w of wanted) {
    const s = srcSheets.find((x) => x.title === w.sheet);
    if (!s) throw new GSheetError("SCHEMA", `The source has no tab "${w.sheet}"`);
    const copied = await src.copySheetTo(s.sheetId, dst.spreadsheetId);
    ids.set(s.sheetId, copied.sheetId);
    copies.push({ sheet: w.sheet, title: w.title, srcId: s.sheetId, sheetId: copied.sheetId, details: await src.sheetDetails(w.sheet) });
  }
  await dst.batchUpdate([
    ...clashes.map((c) => ({ deleteSheet: { sheetId: c.sheetId } })),
    ...copies.map((c) => ({
      updateSheetProperties: {
        properties: { sheetId: c.sheetId, title: c.title, hidden: Boolean(c.details.properties.hidden) },
        fields: "title,hidden"
      }
    }))
  ]);
  const after = await dst.listSheets();
  const taken = new Set(after.flatMap((s) => s.tables.map((t) => t.name)));
  const names = copies.flatMap((c) => {
    const source = srcSheets.find((s) => s.sheetId === c.srcId)?.tables ?? [];
    const copied = after.find((s) => s.sheetId === c.sheetId)?.tables ?? [];
    return copied.flatMap((t) => {
      const name = source.find(
        (s) => s.range.startRowIndex === t.range.startRowIndex && s.range.startColumnIndex === t.range.startColumnIndex
      )?.name;
      if (!name || name === t.name || taken.has(name)) return [];
      taken.add(name);
      return [{ updateTable: { table: { tableId: t.tableId, name }, fields: "name" } }];
    });
  });
  if (names.length) await dst.batchUpdate(names);
  const renames = copies.filter((c) => c.title !== c.sheet).flatMap((c) => [[`${quoteSheet(c.sheet)}!`, `${quoteSheet(c.title)}!`], [`${c.sheet}!`, `${quoteSheet(c.title)}!`]]);
  let formulas = 0;
  for (const c of copies) {
    const grid = await src.getFormulas(quoteSheet(c.sheet));
    const data = [];
    grid.forEach((row, i) => {
      let run = null;
      const flush = () => {
        if (!run) return;
        const a = `${colLetter(run.start + 1)}${i + 1}`;
        const b = `${colLetter(run.start + run.cells.length)}${i + 1}`;
        data.push({ range: `${quoteSheet(c.title)}!${a}:${b}`, values: [run.cells] });
        formulas += run.cells.length;
        run = null;
      };
      row.forEach((cell, j) => {
        if (typeof cell === "string" && cell.startsWith("=")) {
          const f = apply(apply(cell, renames), opts.replace);
          if (run && run.start + run.cells.length === j) run.cells.push(f);
          else {
            flush();
            run = { start: j, cells: [f] };
          }
        } else flush();
      });
      flush();
    });
    if (data.length) await dst.batchUpdateValues(data, "USER_ENTERED");
  }
  for (const c of copies) {
    for (const p of c.details.pivots) {
      const mapped = remapIds(p.pivotTable, ids);
      const next = opts.pivot ? opts.pivot(mapped, { sheet: c.sheet, row: p.row, column: p.column }) : mapped;
      await dst.batchUpdate([
        {
          updateCells: {
            start: { sheetId: c.sheetId, rowIndex: p.row, columnIndex: p.column },
            rows: [{ values: [next ? { pivotTable: next } : {}] }],
            fields: "pivotTable"
          }
        }
      ]);
    }
  }
  const skippedCharts = [];
  const now = await dst.listSheetCharts();
  const titles = new Map(dstSheets.map((d) => [d.sheetId, d.title]));
  for (const c of copies) titles.set(c.sheetId, c.title);
  for (const c of copies) {
    const copied = now.get(c.sheetId) ?? [];
    for (const chart of c.details.charts) {
      const { chartId: _id, position, ...rest } = chart;
      if (!readsOtherSheets(rest, c.srcId)) continue;
      const twin = copied.find((x) => samePlace(x.position, position));
      try {
        if (!rest.spec || !Object.keys(rest.spec).length) throw new Error("Google does not describe this chart type, so it cannot be rebuilt");
        const mapped = remapIds({ ...rest, position }, ids);
        const next = opts.chart ? opts.chart(mapped, { sheet: c.sheet, title: (id) => titles.get(id) }) : mapped;
        if (!next) continue;
        await dst.batchUpdate([
          ...twin ? [{ deleteEmbeddedObject: { objectId: twin.chartId } }] : [],
          { addChart: { chart: addable(next) } }
        ]);
      } catch (e) {
        skippedCharts.push({ sheet: c.title, reason: e instanceof Error ? e.message : String(e) });
      }
    }
  }
  return { sheets: copies.map((c) => ({ title: c.title, sheetId: c.sheetId })), formulas, skippedCharts };
}
var SMOOTH = /* @__PURE__ */ new Set(["LINE", "COMBO", "SCATTER"]);
function addable(chart) {
  const basic = chart?.spec?.basicChart;
  if (!basic || !("lineSmoothing" in basic) || SMOOTH.has(basic.chartType)) return chart;
  const { lineSmoothing: _drop, ...rest } = basic;
  return { ...chart, spec: { ...chart.spec, basicChart: rest } };
}
function readsOtherSheets(chart, own) {
  let found = false;
  const walk = (v) => {
    if (found || !v || typeof v !== "object") return;
    if (Array.isArray(v)) return v.forEach(walk);
    const id = sheetOf(v);
    if (id !== null && id !== own) found = true;
    else Object.values(v).forEach(walk);
  };
  walk(chart);
  return found;
}
var samePlace = (a, b) => {
  const p = a?.overlayPosition;
  const q = b?.overlayPosition;
  return Boolean(p && q) && p.anchorCell?.rowIndex === q.anchorCell?.rowIndex && p.anchorCell?.columnIndex === q.anchorCell?.columnIndex && (p.offsetXPixels ?? 0) === (q.offsetXPixels ?? 0) && (p.offsetYPixels ?? 0) === (q.offsetYPixels ?? 0);
};

// src/model.ts
var import_node_crypto = require("crypto");

// src/codec.ts
var EPOCH_OFFSET_DAYS = 25569;
var MS_PER_DAY = 864e5;
var dateToSerial = (d) => d.getTime() / MS_PER_DAY + EPOCH_OFFSET_DAYS;
var serialToDate = (n) => new Date(Math.round((n - EPOCH_OFFSET_DAYS) * MS_PER_DAY));
function serialize(value, type, dateFormat) {
  if (value === null || value === void 0) return null;
  switch (type) {
    case "string":
      return String(value);
    case "number":
      return Number(value);
    case "boolean":
      return Boolean(value);
    case "date": {
      const d = value instanceof Date ? value : new Date(value);
      return dateFormat === "serial" ? dateToSerial(d) : d.toISOString();
    }
    case "json":
      return JSON.stringify(value);
  }
}
function deserialize(raw, type) {
  if (raw === void 0 || raw === null || raw === "") return null;
  switch (type) {
    case "string":
      return String(raw);
    case "number": {
      const n = Number(raw);
      return Number.isNaN(n) ? null : n;
    }
    case "boolean":
      return raw === true || String(raw).toLowerCase() === "true";
    case "date": {
      const d = typeof raw === "number" ? serialToDate(raw) : new Date(String(raw));
      return Number.isNaN(d.getTime()) ? null : d;
    }
    case "json":
      try {
        return JSON.parse(String(raw));
      } catch {
        return null;
      }
  }
}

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

// src/drivers/grow.ts
var ROW_BUFFER = 100;
var addRowsRequest = (sheetId, length) => ({
  appendDimension: { sheetId, dimension: "ROWS", length }
});
var addColumnsRequest = (sheetId, length) => ({
  appendDimension: { sheetId, dimension: "COLUMNS", length }
});
var isGridError = (err) => /exceeds grid limits|out of (the )?grid|beyond (the )?grid|grid limits/i.test(
  err instanceof Error ? err.message : String(err)
);

// src/drivers/driver.ts
var isFormula = (c) => typeof c === "object" && c !== null && typeof c.formula === "string";
function renderFormula(template, rowNum, letterOf) {
  return template.replace(/\{\{col:(\d+)\}\}/g, (_, i) => `${letterOf(Number(i))}${rowNum}`);
}
function valueRanges(q, rows, width, colOffset, colLetter2) {
  const raw = [];
  const formulas = [];
  for (const { rowNum, values } of rows) {
    const cells = values.slice(0, width);
    for (const { start, cells: run } of cellRuns(cells.map((c) => isFormula(c) ? void 0 : c))) {
      const from = colOffset + start + 1;
      raw.push({
        range: `${q}!${colLetter2(from)}${rowNum}:${colLetter2(from + run.length - 1)}${rowNum}`,
        values: [run.map((c) => c ?? "")]
      });
    }
    cells.forEach((c, i) => {
      if (!isFormula(c)) return;
      const cell = `${colLetter2(colOffset + i + 1)}${rowNum}`;
      formulas.push({
        range: `${q}!${cell}`,
        values: [[renderFormula(c.formula, rowNum, (n) => colLetter2(colOffset + n + 1))]]
      });
    });
  }
  return { raw, formulas };
}
function cellRuns(values) {
  const runs = [];
  let current;
  values.forEach((v, i) => {
    if (v === void 0) {
      current = void 0;
      return;
    }
    if (!current) runs.push(current = { start: i, cells: [] });
    current.cells.push(v);
  });
  return runs;
}

// src/drivers/sheet.ts
var SheetDriver = class {
  constructor(api, cfg) {
    this.api = api;
    this.cfg = cfg;
  }
  api;
  cfg;
  kind = "sheet";
  dateFormat = "iso";
  sheetId;
  width = 0;
  get q() {
    return quoteSheet(this.cfg.tabName);
  }
  async currentHeader() {
    const sheets = await this.api.listSheets();
    if (!sheets.some((s) => s.title === this.cfg.tabName)) return null;
    const first = await this.api.getValues(`${this.q}!1:1`);
    const header = (first[0] ?? []).map((c) => String(c ?? ""));
    while (header.length && !header[header.length - 1]) header.pop();
    return header;
  }
  async init(columns, { migrate }) {
    const sheets = await this.api.listSheets();
    let tab = sheets.find((s) => s.title === this.cfg.tabName);
    if (!tab) {
      if (!this.cfg.create) throw new GSheetError("SCHEMA", `Tab "${this.cfg.tabName}" not found`);
      const res = await this.api.batchUpdate([
        {
          addSheet: {
            properties: {
              title: this.cfg.tabName,
              gridProperties: { columnCount: Math.max(26, columns.length) }
            }
          }
        }
      ]);
      const sheetId = res.replies?.[0]?.addSheet?.properties?.sheetId;
      tab = { sheetId, title: this.cfg.tabName, tables: [], columnCount: Math.max(26, columns.length) };
    }
    this.sheetId = tab.sheetId;
    const first = await this.api.getValues(`${this.q}!1:1`);
    const existing = (first[0] ?? []).map((c) => String(c ?? ""));
    while (existing.length && !existing[existing.length - 1]) existing.pop();
    const missing = columns.filter((c) => !existing.includes(c.name));
    if (missing.length && !migrate && existing.length) {
      throw new GSheetError(
        "SCHEMA",
        `Tab "${this.cfg.tabName}" is missing column(s): ${missing.map((m) => m.name).join(", ")}`
      );
    }
    const header = [...existing, ...missing.map((m) => m.name)];
    if (missing.length) {
      if (tab.columnCount !== void 0 && header.length > tab.columnCount) {
        await this.api.batchUpdate([addColumnsRequest(tab.sheetId, header.length - tab.columnCount)]);
      }
      await this.api.updateValues(`${this.q}!A1`, [header]);
    }
    this.width = header.length;
    return header;
  }
  async arrange(order) {
    const header = await this.currentHeader() ?? [];
    if (this.sheetId === void 0) {
      this.sheetId = (await this.api.listSheets()).find((s) => s.title === this.cfg.tabName)?.sheetId;
    }
    const { requests, header: next } = moveColumnRequests(this.sheetId, 0, header, order);
    if (requests.length) await this.api.batchUpdate(requests);
    return next;
  }
  async readPlan() {
    return { range: `${this.q}!A2:${colLetter(this.width)}`, rows: (values) => values.map((v, i) => ({ rowNum: i + 2, values: v })) };
  }
  async read() {
    const plan = await this.readPlan();
    return plan.range ? plan.rows(await this.api.getValues(plan.range)) : [];
  }
  async append(rows) {
    if (!rows.length) return;
    const values = rows.map(
      (r) => Array.from({ length: this.width }, (_, i) => {
        const c = r[i];
        return c == null || isFormula(c) ? "" : c;
      })
    );
    try {
      await this.api.appendValues(`${this.q}!A1`, values);
    } catch (err) {
      if (!isGridError(err) || this.sheetId === void 0) throw err;
      await this.api.batchUpdate([addRowsRequest(this.sheetId, rows.length + ROW_BUFFER)]);
      await this.api.appendValues(`${this.q}!A1`, values);
    }
  }
  async update(rows) {
    if (!rows.length) return;
    const { raw, formulas } = valueRanges(this.q, rows, this.width, 0, colLetter);
    if (raw.length) await this.api.batchUpdateValues(raw);
    if (formulas.length) await this.api.batchUpdateValues(formulas, "USER_ENTERED");
  }
  async remove(rowNums) {
    if (!rowNums.length) return;
    const requests = [...rowNums].sort((a, b) => b - a).map((rowNum) => ({
      deleteDimension: {
        range: { sheetId: this.sheetId, dimension: "ROWS", startIndex: rowNum - 1, endIndex: rowNum }
      }
    }));
    await this.api.batchUpdate(requests);
  }
};

// src/drivers/table.ts
var COLUMN_TYPE = {
  string: "TEXT",
  number: "DOUBLE",
  boolean: "BOOLEAN",
  date: void 0,
  json: "TEXT"
};
function columnProperty(c, index) {
  const type = c.enum ? "DROPDOWN" : COLUMN_TYPE[c.type];
  return {
    columnIndex: index,
    columnName: c.name,
    ...type ? { columnType: type } : {},
    ...c.enum ? {
      dataValidationRule: {
        condition: {
          type: "ONE_OF_LIST",
          values: c.enum.map((v) => ({ userEnteredValue: v }))
        }
      }
    } : {}
  };
}
var cellData = (v) => v === null || isFormula(v) ? {} : typeof v === "number" ? { userEnteredValue: { numberValue: v } } : typeof v === "boolean" ? { userEnteredValue: { boolValue: v } } : { userEnteredValue: { stringValue: v } };
var TableDriver = class {
  constructor(api, cfg) {
    this.api = api;
    this.cfg = cfg;
  }
  api;
  cfg;
  kind = "table";
  dateFormat = "serial";
  tableId;
  meta;
  /** Every sheet as of the last fetchMeta(): the dropdown sources are looked up here, with no extra read. */
  sheets = [];
  async init(columns, { migrate }) {
    if (!this.cfg.existing) await this.createTable(columns);
    let meta = await this.fetchMeta();
    let header = await this.readHeader(meta);
    const missing = columns.filter((c) => !header.includes(c.name));
    if (missing.length) {
      if (!migrate) {
        throw new GSheetError(
          "SCHEMA",
          `Table "${this.cfg.tableName}" is missing column(s): ${missing.map((m) => m.name).join(", ")}`
        );
      }
      await this.addColumns(meta, missing);
      meta = await this.fetchMeta();
      header = await this.readHeader(meta);
    }
    if (migrate || !this.cfg.existing) await this.syncDropdowns(columns, meta, header);
    return header;
  }
  async arrange(order) {
    const meta = await this.fetchMeta();
    const header = await this.readHeader(meta);
    const { requests, header: next } = moveColumnRequests(meta.range.sheetId, meta.range.startColumnIndex, header, order);
    if (requests.length) await this.api.batchUpdate(requests);
    this.meta = void 0;
    return next;
  }
  /**
   * Points every `dropdownFrom` column at its source column, as an A1 range (Google accepts only that
   * form through the API, not `=Table[Column]`). The Table's column properties are sent whole, so the
   * other columns' dropdowns are sent back too, with any `=Table[Column]` turned into A1 the same way.
   */
  async syncDropdowns(columns, meta, header) {
    const wanted = columns.filter((c) => c.dropdownFrom);
    if (!wanted.length) return;
    const tables = this.sheets.flatMap((s) => s.tables);
    const own = tables.find((t) => t.tableId === meta.tableId) ?? meta;
    const props = header.map((name, i) => {
      const found = own.columnProperties.find((p) => (p.columnIndex ?? 0) === i);
      return { ...found ?? {}, columnIndex: i, columnName: found?.columnName ?? name };
    });
    let changed = false;
    for (const c of wanted) {
      const i = header.indexOf(c.name);
      if (i < 0) continue;
      const value = rangeOf(tables, c.dropdownFrom.table, c.dropdownFrom.column, this.cfg.tableName, c.name);
      const p = props[i];
      const current = p.dataValidationRule?.condition;
      if (p.columnType === "DROPDOWN" && current?.type === "ONE_OF_RANGE" && sameRange(current.values?.[0]?.userEnteredValue, value)) continue;
      props[i] = {
        columnIndex: i,
        columnName: p.columnName,
        columnType: "DROPDOWN",
        dataValidationRule: { condition: { type: "ONE_OF_RANGE", values: [{ userEnteredValue: value }] } }
      };
      changed = true;
    }
    if (!changed) return;
    for (const p of props) {
      const v = p.dataValidationRule?.condition;
      if (v?.type !== "ONE_OF_RANGE") continue;
      const ref = /^=\s*([^[\]]+)\[([^\]]+)\]\s*$/.exec(String(v.values?.[0]?.userEnteredValue ?? ""));
      if (ref) v.values = [{ userEnteredValue: rangeOf(tables, ref[1], ref[2], this.cfg.tableName, p.columnName) }];
    }
    await this.api.batchUpdate([{ updateTable: { table: { tableId: meta.tableId, columnProperties: props }, fields: "columnProperties" } }]);
  }
  async createTable(columns) {
    const sheets = await this.api.listSheets();
    const tab = sheets.find((s) => s.title === this.cfg.tabName);
    const q = quoteSheet(this.cfg.tabName);
    let sheetId;
    if (tab) {
      sheetId = tab.sheetId;
      const grow = [];
      if (tab.columnCount !== void 0 && columns.length > tab.columnCount) {
        grow.push(addColumnsRequest(sheetId, columns.length - tab.columnCount));
      }
      if (tab.rowCount !== void 0 && tab.rowCount < 2) grow.push(addRowsRequest(sheetId, 2 - tab.rowCount));
      if (grow.length) await this.api.batchUpdate(grow);
      const first = await this.api.getValues(`${q}!1:1`);
      if (first[0]?.some((c) => c !== "" && c != null)) {
        throw new GSheetError(
          "SCHEMA",
          `Tab "${this.cfg.tabName}" already has data but no Table named "${this.cfg.tableName}". Use source: "sheet" (or "auto"), or convert the range to a table in Google Sheets first.`
        );
      }
    } else {
      const res = await this.api.batchUpdate([
        {
          addSheet: {
            properties: {
              title: this.cfg.tabName,
              gridProperties: { columnCount: Math.max(26, columns.length) }
            }
          }
        }
      ]);
      sheetId = res.replies?.[0]?.addSheet?.properties?.sheetId;
    }
    await this.api.updateValues(`${q}!A1`, [columns.map((c) => c.name)]);
    await this.api.batchUpdate([
      {
        addTable: {
          table: {
            name: this.cfg.tableName,
            range: {
              sheetId,
              startRowIndex: 0,
              endRowIndex: 2,
              // header + one empty row; appendCells fills it first
              startColumnIndex: 0,
              endColumnIndex: columns.length
            },
            columnProperties: columns.map(columnProperty)
          }
        }
      },
      // date columns: a locale-aware date and time format on every row below the header
      ...columns.flatMap(
        (c, i) => c.type === "date" ? [
          {
            repeatCell: {
              range: { sheetId, startRowIndex: 1, startColumnIndex: i, endColumnIndex: i + 1 },
              cell: { userEnteredFormat: { numberFormat: { type: "DATE_TIME" } } },
              fields: "userEnteredFormat.numberFormat"
            }
          }
        ] : []
      )
    ]);
  }
  async currentHeader() {
    let meta;
    try {
      meta = await this.fetchMeta();
    } catch (e) {
      if (e instanceof GSheetError && e.code === "SCHEMA") return null;
      throw e;
    }
    return this.readHeader(meta);
  }
  async fetchMeta() {
    const sheets = await this.api.listSheets();
    this.sheets = sheets;
    for (const s of sheets) {
      const t = s.tables.find((t2) => this.tableId ? t2.tableId === this.tableId : t2.name === this.cfg.tableName);
      if (t) {
        this.tableId = t.tableId;
        this.meta = t;
        return t;
      }
    }
    throw new GSheetError("SCHEMA", `Table "${this.cfg.tableName}" not found`);
  }
  async readHeader(meta) {
    const r = meta.range;
    const q = quoteSheet(meta.sheetTitle);
    const row = r.startRowIndex + 1;
    const rows = await this.api.getValues(
      `${q}!${colLetter(r.startColumnIndex + 1)}${row}:${colLetter(r.endColumnIndex)}${row}`
    );
    const fromCells = (rows[0] ?? []).map((c) => String(c ?? ""));
    if (fromCells.some(Boolean)) return fromCells;
    return [...meta.columnProperties].sort((a, b) => a.columnIndex - b.columnIndex).map((c) => String(c.columnName));
  }
  /**
   * Extends the table to the right to make room for new columns.
   *
   * Only the table `range` is updated. The definitions of the existing columns (dropdowns that point
   * at other tables, column types, ...) are not sent back, because Google rejects some of them in the
   * form it returns them (for example `=Person[Name]`). New columns get the default column type in Sheets.
   */
  async addColumns(meta, missing) {
    const names = missing.map((m) => m.name).join(", ");
    try {
      const r = meta.range;
      const q = quoteSheet(meta.sheetTitle);
      const needCols = r.endColumnIndex + missing.length;
      if (meta.gridColumns !== void 0 && needCols > meta.gridColumns) {
        await this.api.batchUpdate([addColumnsRequest(r.sheetId, needCols - meta.gridColumns)]);
      }
      await this.api.updateValues(
        `${q}!${colLetter(r.endColumnIndex + 1)}${r.startRowIndex + 1}`,
        [missing.map((m) => m.name)]
      );
      await this.api.batchUpdate([
        {
          updateTable: {
            table: {
              tableId: meta.tableId,
              range: { ...r, endColumnIndex: r.endColumnIndex + missing.length }
            },
            fields: "range"
          }
        }
      ]);
    } catch (err) {
      throw new GSheetError(
        "SCHEMA",
        `Could not add column(s) ${names} to Table "${this.cfg.tableName}": ${err instanceof Error ? err.message : String(err)}. Add the column(s) in Google Sheets yourself and set migrate: false, or point idColumn at a column you already have.`,
        { cause: err }
      );
    }
  }
  async readPlan() {
    const meta = await this.fetchMeta();
    const r = meta.range;
    const firstRow = r.startRowIndex + 2;
    const lastRow = r.endRowIndex - (meta.hasFooter ? 1 : 0);
    const rows = (values) => values.map((v, i) => ({ rowNum: firstRow + i, values: v }));
    if (lastRow < firstRow) return { range: null, rows };
    const q = quoteSheet(meta.sheetTitle);
    return { range: `${q}!${colLetter(r.startColumnIndex + 1)}${firstRow}:${colLetter(r.endColumnIndex)}${lastRow}`, rows };
  }
  async read() {
    const plan = await this.readPlan();
    return plan.range ? plan.rows(await this.api.getValues(plan.range)) : [];
  }
  width(meta) {
    return meta.range.endColumnIndex - meta.range.startColumnIndex;
  }
  async append(rows) {
    if (!rows.length) return;
    const meta = this.meta ?? await this.fetchMeta();
    const width = this.width(meta);
    const sheetId = meta.range.sheetId;
    let r = meta.range;
    let bodyRows = r.endRowIndex - r.startRowIndex - 1 - (meta.hasFooter ? 1 : 0);
    if (bodyRows === 0 && !meta.hasFooter) {
      if (meta.gridRows !== void 0 && r.endRowIndex + 1 > meta.gridRows) {
        await this.api.batchUpdate([addRowsRequest(sheetId, ROW_BUFFER)]);
        meta.gridRows += ROW_BUFFER;
      }
      r = { ...r, endRowIndex: r.endRowIndex + 1 };
      await this.api.batchUpdate([{ updateTable: { table: { tableId: meta.tableId, range: r }, fields: "range" } }]);
      meta.range = r;
      bodyRows = 1;
    }
    if (bodyRows === 1) {
      const rowNum = r.startRowIndex + 2;
      const q = quoteSheet(meta.sheetTitle);
      const range = `${q}!${colLetter(r.startColumnIndex + 1)}${rowNum}:${colLetter(r.endColumnIndex)}${rowNum}`;
      const [seed] = await this.api.getValues(range);
      if (!(seed ?? []).some((v) => v !== "" && v != null && v !== false)) {
        const first = Array.from({ length: width }, (_, i) => rows[0][i] ?? void 0);
        await this.api.batchUpdateValues(
          cellRuns(first.map((c) => c === null || isFormula(c) ? void 0 : c)).map(({ start, cells }) => {
            const from = r.startColumnIndex + start + 1;
            return {
              range: `${q}!${colLetter(from)}${rowNum}:${colLetter(from + cells.length - 1)}${rowNum}`,
              values: [cells]
            };
          })
        );
        rows = rows.slice(1);
        if (!rows.length) return;
      }
    }
    const needRows = meta.range.endRowIndex + rows.length;
    if (meta.gridRows !== void 0 && needRows > meta.gridRows) {
      await this.api.batchUpdate([addRowsRequest(sheetId, needRows - meta.gridRows + ROW_BUFFER)]);
    }
    const request = [
      {
        appendCells: {
          // Google drops the values when only tableId is given: sheetId is required too.
          sheetId,
          tableId: meta.tableId,
          rows: rows.map((r2) => ({
            values: Array.from({ length: width }, (_, i) => cellData(r2[i] ?? null))
          })),
          fields: "userEnteredValue"
        }
      }
    ];
    try {
      await this.api.batchUpdate(request);
    } catch (err) {
      if (!isGridError(err)) throw err;
      await this.api.batchUpdate([addRowsRequest(sheetId, rows.length + ROW_BUFFER)]);
      await this.api.batchUpdate(request);
    }
  }
  async update(rows) {
    if (!rows.length) return;
    const meta = this.meta ?? await this.fetchMeta();
    const r = meta.range;
    const q = quoteSheet(meta.sheetTitle);
    const width = this.width(meta);
    const { raw, formulas } = valueRanges(q, rows, width, r.startColumnIndex, colLetter);
    if (raw.length) await this.api.batchUpdateValues(raw);
    if (formulas.length) await this.api.batchUpdateValues(formulas, "USER_ENTERED");
  }
  async remove(rowNums) {
    if (!rowNums.length) return;
    const meta = this.meta ?? await this.fetchMeta();
    const r = meta.range;
    let targets = [...new Set(rowNums)];
    const top = r.startRowIndex + 2;
    const bodyRows = r.endRowIndex - r.startRowIndex - 1 - (meta.hasFooter ? 1 : 0);
    if (bodyRows > 0 && targets.length >= bodyRows && targets.includes(top)) {
      targets = targets.filter((n) => n !== top);
      await this.clearKeepingFormulas(meta, top);
    }
    if (!targets.length) return;
    const requests = targets.sort((a, b) => b - a).map((rowNum) => ({
      deleteRange: {
        range: {
          sheetId: r.sheetId,
          startRowIndex: rowNum - 1,
          endRowIndex: rowNum,
          startColumnIndex: r.startColumnIndex,
          endColumnIndex: r.endColumnIndex
        },
        shiftDimension: "ROWS"
      }
    }));
    await this.api.batchUpdate(requests);
  }
  async clearKeepingFormulas(meta, rowNum) {
    const r = meta.range;
    const q = quoteSheet(meta.sheetTitle);
    const width = this.width(meta);
    const range = `${q}!${colLetter(r.startColumnIndex + 1)}${rowNum}:${colLetter(r.endColumnIndex)}${rowNum}`;
    const mask = (await this.api.formulaMask?.(range))?.[0] ?? [];
    const cells = Array.from({ length: width }, (_, i) => mask[i] ? void 0 : "");
    await this.api.batchUpdateValues(
      cellRuns(cells).map(({ start, cells: run }) => {
        const from = r.startColumnIndex + start + 1;
        return {
          range: `${q}!${colLetter(from)}${rowNum}:${colLetter(from + run.length - 1)}${rowNum}`,
          values: [run]
        };
      })
    );
  }
};
function rangeOf(tables, table, column, owner, field) {
  const t = tables.find((x) => x.name === table);
  if (!t) throw new GSheetError("SCHEMA", `Table "${owner}", column "${field}": dropdownFrom table "${table}" not found`);
  const p = t.columnProperties.find((c) => c.columnName === column);
  if (!p) throw new GSheetError("SCHEMA", `Table "${owner}", column "${field}": table "${table}" has no column "${column}"`);
  const letter = colLetter(t.range.startColumnIndex + (p.columnIndex ?? 0) + 1);
  return `=${quoteSheet(t.sheetTitle)}!$${letter}$${t.range.startRowIndex + 2}:$${letter}`;
}
var sameRange = (a, b) => {
  const plain = (v) => v.replace(/'((?:[^']|'')+)'!/g, (_m, t) => `${t.replace(/''/g, "'")}!`);
  return typeof a === "string" && plain(a) === plain(b);
};

// src/drivers/resolve.ts
async function resolveDriver(api, spec) {
  const tableName = spec.table ?? spec.name;
  const tabName = spec.sheet ?? spec.name;
  const sheets = await api.listSheets();
  if (spec.source !== "sheet") {
    const table = sheets.flatMap((s) => s.tables).find((t) => t.name === tableName);
    if (table) {
      return new TableDriver(api, {
        tableName,
        tabName: table.sheetTitle,
        existing: true
      });
    }
  }
  const tab = sheets.find((s) => s.title === tabName);
  if (spec.source === "sheet" || spec.source === "auto" && tab) {
    return new SheetDriver(api, {
      tabName,
      existing: Boolean(tab),
      create: spec.create
    });
  }
  if (!spec.create) {
    throw new GSheetError(
      "SCHEMA",
      `Table "${tableName}" not found and create is disabled`
    );
  }
  return new TableDriver(api, { tableName, tabName, existing: false });
}

// src/query.ts
var OP_KEYS = /* @__PURE__ */ new Set([
  "eq",
  "ne",
  "gt",
  "gte",
  "lt",
  "lte",
  "in",
  "notIn",
  "contains",
  "startsWith",
  "endsWith"
]);
var isOperator = (v) => typeof v === "object" && v !== null && !Array.isArray(v) && !(v instanceof Date) && Object.keys(v).length > 0 && Object.keys(v).every((k) => OP_KEYS.has(k));
var norm = (v) => v instanceof Date ? v.getTime() : v;
var comparable = (a, b) => a != null && b != null && typeof a === typeof b;
var str = (v) => String(v ?? "").toLowerCase();
function matches(row, where) {
  if (!where) return true;
  if (typeof where === "function") return where(row);
  for (const [key, cond] of Object.entries(where)) {
    const val = norm(row[key]);
    if (!isOperator(cond)) {
      if (val !== norm(cond)) return false;
      continue;
    }
    if ("eq" in cond && val !== norm(cond.eq)) return false;
    if ("ne" in cond && val === norm(cond.ne)) return false;
    if ("gt" in cond && !(comparable(val, norm(cond.gt)) && val > norm(cond.gt)))
      return false;
    if ("gte" in cond && !(comparable(val, norm(cond.gte)) && val >= norm(cond.gte)))
      return false;
    if ("lt" in cond && !(comparable(val, norm(cond.lt)) && val < norm(cond.lt)))
      return false;
    if ("lte" in cond && !(comparable(val, norm(cond.lte)) && val <= norm(cond.lte)))
      return false;
    if (cond.in && !cond.in.map(norm).includes(val))
      return false;
    if (cond.notIn && cond.notIn.map(norm).includes(val))
      return false;
    if (cond.contains !== void 0 && !str(val).includes(str(cond.contains)))
      return false;
    if (cond.startsWith !== void 0 && !str(val).startsWith(str(cond.startsWith)))
      return false;
    if (cond.endsWith !== void 0 && !str(val).endsWith(str(cond.endsWith)))
      return false;
  }
  return true;
}
function sortRows(rows, orderBy) {
  if (!orderBy) return rows;
  const keys = Array.isArray(orderBy) ? orderBy : [orderBy];
  return [...rows].sort((a, b) => {
    for (const { field, dir = "asc" } of keys) {
      const m = dir === "asc" ? 1 : -1;
      const x = norm(a[field]);
      const y = norm(b[field]);
      if (x == null && y == null) continue;
      if (x == null) return 1;
      if (y == null) return -1;
      if (x > y) return m;
      if (x < y) return -m;
    }
    return 0;
  });
}
function toKey(v, type) {
  if (v === null || v === void 0 || v === "") return null;
  const n = v instanceof Date ? v.getTime() : type === "date" ? new Date(v).getTime() : Number(v);
  return Number.isNaN(n) ? null : n;
}

// src/join.ts
async function join(left, right, opts) {
  const [lk, rk] = opts.on;
  const type = opts.type ?? "left";
  const leftRows = await left.findMany({
    where: opts.where,
    orderBy: opts.orderBy
  });
  if (leftRows.length && opts.as in leftRows[0]) {
    throw new GSheetError(
      "VALIDATION",
      `join: "${opts.as}" collides with a field of the left model`
    );
  }
  const keys = [
    ...new Set(
      leftRows.map((r) => norm(r[lk])).filter((k) => k != null)
    )
  ];
  const groups = /* @__PURE__ */ new Map();
  if (keys.length) {
    const keySet = new Set(keys);
    const where = opts.rightWhere ? (row) => keySet.has(norm(row[rk])) && matches(row, opts.rightWhere) : { [rk]: { in: keys } };
    for (const r of await right.findMany({ where })) {
      const k = norm(r[rk]);
      if (k == null) continue;
      const list = groups.get(k);
      list ? list.push(r) : groups.set(k, [r]);
    }
  }
  const out = [];
  for (const l of leftRows) {
    const lkVal = norm(l[lk]);
    const found = lkVal == null ? [] : groups.get(lkVal) ?? [];
    if (opts.many) {
      if (!found.length && type === "inner") continue;
      out.push({ ...l, [opts.as]: [...found] });
    } else {
      const first = found[0] ?? null;
      if (!first && type === "inner") continue;
      out.push({ ...l, [opts.as]: first });
    }
  }
  const start = opts.offset ?? 0;
  return out.slice(start, opts.limit != null ? start + opts.limit : void 0);
}

// src/model.ts
var RESERVED = ["id"];
var Model = class {
  constructor(name, schema, opts, getApi) {
    this.name = name;
    this.opts = opts;
    this.getApi = getApi;
    this.idColumn = opts.idColumn ?? "id";
    this.fields = {};
    for (const [key, def] of Object.entries(schema)) {
      if (RESERVED.includes(key)) {
        throw new GSheetError("SCHEMA", `[${name}] "${key}" is reserved: it is the row id`);
      }
      if (key === this.idColumn) {
        throw new GSheetError(
          "SCHEMA",
          `[${name}] "${key}" is the idColumn, so it is the row's \`id\` property. Remove it from the schema.`
        );
      }
      let f = typeof def === "string" ? { type: def } : def;
      if (f.formula !== void 0) {
        if (typeof f.formula !== "string" || !f.formula.trim().startsWith("=")) {
          throw new GSheetError("SCHEMA", `[${name}] "${key}": formula must be a string that starts with "="`);
        }
        f = { ...f, computed: true };
      }
      if (f.dropdownFrom && (f.type !== "string" || f.computed || f.enum)) {
        throw new GSheetError("SCHEMA", `[${name}] "${key}": dropdownFrom needs a plain string field (not computed, formula or enum)`);
      }
      if (f.auto && f.type !== "date") {
        throw new GSheetError("SCHEMA", `[${name}] "${key}": auto needs a date field`);
      }
      if (f.computed) {
        const clash = ["required", "unique", "default", "auto"].filter(
          (o) => f[o] !== void 0 && f[o] !== false
        );
        if (clash.length) {
          throw new GSheetError(
            "SCHEMA",
            `[${name}] "${key}" is computed (filled by the sheet), so it cannot have: ${clash.join(", ")}`
          );
        }
      }
      this.fields[key] = f;
    }
    this.autoFields = Object.keys(this.fields).filter((k) => this.fields[k].auto);
    this.computedFields = Object.keys(this.fields).filter((k) => this.fields[k].computed);
    this.formulaFields = Object.keys(this.fields).filter((k) => this.fields[k].formula !== void 0);
    const idSpec = { name: this.idColumn, type: "string" };
    const fieldSpecs = Object.entries(this.fields).filter(([, f]) => !f.computed || f.formula !== void 0).map(([n, f]) => ({ name: n, type: f.type, enum: f.enum, dropdownFrom: f.dropdownFrom }));
    this.columns = opts.idPosition === "last" ? [...fieldSpecs, idSpec] : [idSpec, ...fieldSpecs];
    this.types = new Map([
      [this.idColumn, "string"],
      ...Object.entries(this.fields).map(([n, f]) => [n, f.type])
    ]);
    this.managed = new Set(this.types.keys());
    this.writable = new Set(this.columns.map((c) => c.name));
  }
  name;
  opts;
  getApi;
  fields;
  idColumn;
  autoFields;
  computedFields;
  /** Fields with a `formula`, and their template once the header is known (`{{col:N}}` placeholders). */
  formulaFields;
  formulas = /* @__PURE__ */ new Map();
  /** Columns the model reads: the id column and every field. */
  managed;
  /** Columns the model writes: the id column and every field that is not computed. */
  writable;
  types;
  /** Columns the model may create or add to the sheet (computed ones are owned by the sheet). */
  columns;
  driver;
  header = [];
  ready;
  cache;
  /** Rows fetched ahead by `db.readMany`: the next read takes them once, unless they are older than `until`. */
  primed;
  /** A new row id, from `generateId` when given. */
  newId() {
    return this.opts.generateId ? this.opts.generateId() : (0, import_node_crypto.randomUUID)();
  }
  /* ------------------------------ setup ------------------------------ */
  /** "table" or "sheet" once connected (after the first call or sync()). */
  get source() {
    return this.driver?.kind;
  }
  /**
   * Compares the spreadsheet with the schema without writing anything: whether the Table or tab
   * exists, and which columns are missing or extra. Use it to check a spreadsheet before pointing an
   * app at it, or in a script that reports differences.
   */
  async check() {
    const o = this.opts;
    const expected = this.columns.map((c) => c.name);
    const computed = this.computedFields.filter((k) => this.fields[k].formula === void 0);
    const absent = { model: this.name, source: null, missing: expected, missingComputed: computed, extra: [], ok: false, ordered: false };
    let driver = o.driver;
    if (!driver) {
      try {
        driver = await resolveDriver(this.getApi(), {
          name: this.name,
          source: o.source ?? "auto",
          table: o.table,
          sheet: o.sheet,
          create: false
        });
      } catch (e) {
        if (e instanceof GSheetError && e.code === "SCHEMA") return absent;
        throw e;
      }
    }
    if (!driver.currentHeader) {
      throw new GSheetError("CONFIG", `[${this.name}] this driver cannot be checked: it has no currentHeader()`);
    }
    const header = await driver.currentHeader();
    if (header === null) return absent;
    const order = this.orderFor(header);
    const known = /* @__PURE__ */ new Set([...expected, ...this.computedFields]);
    const missing = expected.filter((c) => !header.includes(c));
    return {
      model: this.name,
      source: driver.kind,
      missing,
      missingComputed: computed.filter((c) => !header.includes(c)),
      extra: header.filter((c) => c && !known.has(c)),
      ok: missing.length === 0,
      ordered: moveColumnRequests(0, 0, header, order).requests.length === 0
    };
  }
  /**
   * The column order of the schema: the fields as declared (computed ones too), then columns the
   * schema does not know, with the id column first or last (`idPosition`).
   */
  orderFor(header) {
    const fields = Object.keys(this.fields);
    const known = /* @__PURE__ */ new Set([this.idColumn, ...fields]);
    const extras = header.filter((c) => c && !known.has(c));
    return this.opts.idPosition === "last" ? [...fields, ...extras, this.idColumn] : [this.idColumn, ...fields, ...extras];
  }
  /**
   * Moves the columns into schema order (see `orderFor`) and returns the new header. Data, formulas
   * and references to the columns move with them; nothing is deleted. Needs `migrate` on.
   */
  async arrange() {
    await this.sync();
    const driver = this.driver;
    if (this.opts.migrate === false) {
      throw new GSheetError("CONFIG", `[${this.name}] arrange() changes the sheet: it needs migrate on`);
    }
    if (!driver.arrange) throw new GSheetError("CONFIG", `[${this.name}] this driver cannot arrange columns`);
    this.header = await driver.arrange(this.orderFor(this.header));
    this.formulas = new Map(this.formulaFields.map((k) => [k, this.compileFormula(k, this.fields[k].formula)]));
    this.invalidate();
    return this.header;
  }
  /** Connects, creates the tab/table if allowed and adds missing columns. Runs automatically. */
  sync() {
    this.ready ??= this.init().catch((e) => {
      this.ready = void 0;
      throw e;
    });
    return this.ready;
  }
  async init() {
    const o = this.opts;
    const driver = o.driver ?? await resolveDriver(this.getApi(), {
      name: this.name,
      source: o.source ?? "auto",
      table: o.table,
      sheet: o.sheet,
      create: o.create ?? true
    });
    this.header = await driver.init(this.columns, { migrate: o.migrate ?? true });
    this.formulas = new Map(this.formulaFields.map((k) => [k, this.compileFormula(k, this.fields[k].formula)]));
    this.driver = driver;
  }
  /**
   * `{column}` -> `{{col:N}}` (N = header position). `{id}` is the id column. Braces that do not hold a
   * name, such as the array literal `{1;2}`, are left alone; an unknown name is a SCHEMA error.
   */
  compileFormula(key, formula) {
    return formula.replace(/\{([A-Za-z_][\w ]*)\}/g, (_whole, name) => {
      const col = name === "id" ? this.idColumn : name;
      const i = this.header.indexOf(col);
      if (i < 0) {
        throw new GSheetError("SCHEMA", `[${this.name}] "${key}": formula refers to {${name}}, which is not a column`);
      }
      return `{{col:${i}}}`;
    });
  }
  /* ------------------------------ mapping ------------------------------ */
  /** Property name of a column: the id column is exposed as `id`. */
  prop(col) {
    return col === this.idColumn ? "id" : col;
  }
  typeOf(col) {
    return this.types.get(col) ?? "string";
  }
  toRow(raw) {
    const row = {};
    for (const k of this.computedFields) row[k] = null;
    this.header.forEach((col, i) => {
      if (this.managed.has(col)) row[this.prop(col)] = deserialize(raw[i], this.typeOf(col));
    });
    return row;
  }
  /** A whole new row. Columns the model does not write are left empty. */
  toCells(rec) {
    const driver = this.driver;
    return this.header.map(
      (col) => this.writable.has(col) ? serialize(rec[this.prop(col)], this.typeOf(col), driver.dateFormat) : null
    );
  }
  /**
   * Only the cells of `keys` (property names). Every other cell is `undefined`, which the drivers
   * leave untouched, so formulas and columns the model does not own are never overwritten.
   */
  toPatch(rec, keys) {
    const driver = this.driver;
    return this.header.map(
      (col) => this.writable.has(col) && keys.has(this.prop(col)) ? serialize(rec[this.prop(col)], this.typeOf(col), driver.dateFormat) : void 0
    );
  }
  async load(fresh = false) {
    await this.sync();
    const ttl = this.opts.cache ? this.opts.cache.ttlMs : 0;
    if (!fresh && ttl && this.cache && Date.now() - this.cache.at < ttl) return this.cache.rows;
    const counts = this.header.map((col) => !this.fields[col]?.computed);
    const primed = !fresh && this.primed && this.primed.until > Date.now() ? this.primed.raw : void 0;
    this.primed = void 0;
    const rows = (primed ?? await this.driver.read()).filter((r) => r.values.some((v, i) => counts[i] !== false && v !== "" && v != null && v !== false)).map((r) => ({ rowNum: r.rowNum, row: this.toRow(r.values) }));
    if (this.opts.healIds ?? this.idColumn === "id") {
      const orphans = rows.filter((r) => !r.row.id);
      if (orphans.length) {
        const now = /* @__PURE__ */ new Date();
        const updates = orphans.map((o) => {
          const r = o.row;
          const keys = /* @__PURE__ */ new Set(["id"]);
          r.id = this.newId();
          for (const k of this.autoFields) {
            if (r[k] == null) {
              r[k] = now;
              keys.add(k);
            }
          }
          return { rowNum: o.rowNum, values: this.toPatch(r, keys) };
        });
        await this.driver.update(updates);
      }
    }
    this.cache = ttl ? { at: Date.now(), rows } : void 0;
    return rows;
  }
  invalidate() {
    this.cache = void 0;
    this.primed = void 0;
  }
  /**
   * For `db.readMany`: connects, and says which range this model would read, with a function that takes the fetched values. Null
   * when there is nothing to fetch (the model's cache is fresh, the driver cannot plan a read, or the Table is empty).
   * @internal
   */
  async prefetch(maxAgeMs) {
    await this.sync();
    const ttl = this.opts.cache ? this.opts.cache.ttlMs : 0;
    if (ttl && this.cache && Date.now() - this.cache.at < ttl) return null;
    const plan = await this.driver.readPlan?.();
    if (!plan) return null;
    const take = (values) => {
      this.primed = { raw: plan.rows(values), until: Date.now() + maxAgeMs };
    };
    if (plan.range === null) {
      take([]);
      return null;
    }
    return { api: this.getApi(), range: plan.range, take };
  }
  /* ------------------------------ validation ------------------------------ */
  normalize(key, def, v) {
    if (v === null || v === void 0) return null;
    const bad = (what) => new GSheetError("VALIDATION", `[${this.name}] "${key}" must be ${what}`);
    switch (def.type) {
      case "string":
        if (typeof v !== "string") throw bad("a string");
        if (def.enum && !def.enum.includes(v)) throw bad(`one of: ${def.enum.join(", ")}`);
        return v;
      case "number":
        if (typeof v !== "number" || !Number.isFinite(v)) throw bad("a finite number");
        return v;
      case "boolean":
        if (typeof v !== "boolean") throw bad("a boolean");
        return v;
      case "date": {
        const d = v instanceof Date ? v : new Date(v);
        if (Number.isNaN(d.getTime())) throw bad("a valid date");
        return d;
      }
      case "json":
        try {
          JSON.stringify(v);
        } catch {
          throw bad("JSON-serializable");
        }
        return v;
    }
  }
  requireValue(key, def, v) {
    if (def.required && (v === null || v === void 0 || v === "")) {
      throw new GSheetError("VALIDATION", `[${this.name}] "${key}" is required`);
    }
  }
  assertKnown(input, allowId) {
    for (const k of Object.keys(input)) {
      if (!(k in this.fields) && !(allowId && k === "id")) {
        throw new GSheetError("VALIDATION", `[${this.name}] unknown field "${k}"`);
      }
      if (this.fields[k]?.computed && input[k] !== void 0) {
        throw new GSheetError("VALIDATION", `[${this.name}] "${k}" is computed by the sheet and cannot be written`);
      }
    }
  }
  /**
   * `inserting`: every record is a new row, so any existing row (or an earlier record of the batch)
   * with the same value is a conflict, even with the same id. Otherwise a record may keep its own value.
   */
  assertUnique(records, existing, inserting, only) {
    const keys = only ?? ["id", ...Object.keys(this.fields).filter((k) => this.fields[k].unique)];
    for (const key of keys) {
      const owners = new Map(
        existing.map((e) => [norm(e.row[key]), inserting ? e : e.row.id])
      );
      for (const rec of records) {
        const v = norm(rec[key]);
        if (v == null) continue;
        const owner = owners.get(v);
        const self = inserting ? rec : rec.id;
        if (owner !== void 0 && owner !== self) {
          throw new GSheetError("UNIQUE", `[${this.name}] "${key}" must be unique (duplicate: ${String(v)})`);
        }
        owners.set(v, self);
      }
    }
  }
  /* ------------------------------ read ------------------------------ */
  async findMany(opts = {}) {
    const rows = (await this.load(opts.fresh)).map((l) => l.row).filter((r) => matches(r, opts.where));
    const sorted = sortRows(rows, opts.orderBy);
    const start = opts.offset ?? 0;
    const end = opts.limit != null ? start + opts.limit : void 0;
    return sorted.slice(start, end).map((r) => ({ ...r }));
  }
  async findFirst(where) {
    return (await this.findMany({ where, limit: 1 }))[0] ?? null;
  }
  findById(id) {
    return this.findFirst({ id });
  }
  async count(where) {
    return (await this.load()).filter((l) => matches(l.row, where)).length;
  }
  /* ------------------------------ create ------------------------------ */
  async create(data) {
    return (await this.createMany([data]))[0];
  }
  async createMany(items) {
    return this.insert(items);
  }
  /**
   * Same as `createMany`. Given ids and values (including `auto` date fields) are kept as they are,
   * which is what you want when moving or back-filling rows, for example when splitting a table into shards.
   */
  async importMany(rows) {
    return this.insert(rows);
  }
  async insert(items) {
    if (!items.length) return [];
    await this.sync();
    const now = /* @__PURE__ */ new Date();
    const records = items.map((item) => {
      const input = item;
      this.assertKnown(input, true);
      const rec = {};
      for (const [key, def] of Object.entries(this.fields)) {
        if (def.computed) {
          rec[key] = null;
          continue;
        }
        let v = input[key];
        if (v === void 0 && def.auto) v = now;
        else if (v === void 0 && def.default !== void 0) {
          v = typeof def.default === "function" ? def.default() : def.default;
        }
        rec[key] = this.normalize(key, def, v);
        this.requireValue(key, def, rec[key]);
      }
      rec.id = input.id ?? this.newId();
      return rec;
    });
    this.assertUnique(records, await this.load(true), true);
    await this.driver.append(records.map((r) => this.toCells(r)));
    this.invalidate();
    if (this.formulas.size) await this.writeFormulas(records.map((r) => r.id));
    return records;
  }
  /**
   * Writes the formula cells of the rows just added. Google may place appended rows in an empty row
   * of the table, so the row numbers are read back by id first instead of being guessed.
   */
  async writeFormulas(ids) {
    const wanted = new Set(ids);
    const rows = (await this.load(true)).filter((l) => wanted.has(l.row.id));
    const index = new Map(this.header.map((c, i) => [c, i]));
    await this.driver.update(
      rows.map((l) => {
        const values = this.header.map(() => void 0);
        for (const [key, template] of this.formulas) {
          const i = index.get(key);
          if (i !== void 0) values[i] = { formula: template };
        }
        return { rowNum: l.rowNum, values };
      })
    );
    this.invalidate();
  }
  /* ------------------------------ update ------------------------------ */
  async update(where, data) {
    const patch = data;
    this.assertKnown(patch, false);
    const all = await this.load(true);
    const targets = all.filter((l) => matches(l.row, where));
    if (!targets.length) return [];
    return this.applyUpdate(all, targets, patch);
  }
  applyUpdate(all, targets, patch) {
    return this.applyPatches(all, targets.map((target) => ({ target, patch })));
  }
  /** Each target row gets its own patch, in one write. A given `auto` date wins over "now". */
  async applyPatches(all, items) {
    const now = /* @__PURE__ */ new Date();
    const touched = /* @__PURE__ */ new Set();
    const next = items.map(({ target, patch }) => {
      const clean = {};
      for (const [key, v] of Object.entries(patch)) {
        if (v === void 0) continue;
        const def = this.fields[key];
        clean[key] = this.normalize(key, def, v);
        this.requireValue(key, def, clean[key]);
        touched.add(key);
      }
      const keys = new Set(Object.keys(clean));
      const rec = { ...target.row, ...clean };
      for (const k of this.autoFields) {
        if (this.fields[k].auto !== "update") continue;
        keys.add(k);
        if (!(k in clean)) rec[k] = now;
      }
      return { rowNum: target.rowNum, rec, keys };
    });
    const touchedUnique = [...touched].filter((k) => this.fields[k].unique);
    if (touchedUnique.length) this.assertUnique(next.map((n) => n.rec), all, false, touchedUnique);
    await this.driver.update(next.map((n) => ({ rowNum: n.rowNum, values: this.toPatch(n.rec, n.keys) })));
    this.invalidate();
    return next.map((n) => n.rec);
  }
  /**
   * Writes many rows by id after one read: a row whose id is in the sheet gets the fields given (its
   * other cells stay as they are), a new id is added as a row. Values given for `auto` dates are kept,
   * so copying rows from another store keeps their timestamps. Returns the rows in the order given.
   */
  async saveMany(rows) {
    return (await this.saveSplit(rows)).rows;
  }
  /** `saveMany`, also telling which ids were added. Used by sharded models to move rows. @internal */
  async saveSplit(rows) {
    if (!rows.length) return { rows: [], created: /* @__PURE__ */ new Set() };
    await this.sync();
    const seen = /* @__PURE__ */ new Set();
    for (const input of rows) {
      this.assertKnown(input, true);
      this.requireId(input.id);
      if (seen.has(input.id)) {
        throw new GSheetError("VALIDATION", `[${this.name}] id "${String(input.id)}" appears twice in saveMany`);
      }
      seen.add(input.id);
    }
    const all = await this.load(true);
    const byId = new Map(all.map((l) => [l.row.id, l]));
    const updates = [];
    const inserts = [];
    for (const input of rows) {
      const target = byId.get(input.id);
      if (!target) {
        inserts.push(input);
        continue;
      }
      const { id: _id, ...patch } = input;
      updates.push({ target, patch });
    }
    const out = /* @__PURE__ */ new Map();
    if (updates.length) for (const row of await this.applyPatches(all, updates)) out.set(row.id, row);
    if (inserts.length) for (const row of await this.insert(inserts)) out.set(row.id, row);
    return {
      rows: rows.map((input) => out.get(input.id)),
      created: new Set(inserts.map((input) => input.id))
    };
  }
  requireId(id) {
    if (id === null || id === void 0 || id === "") {
      throw new GSheetError("VALIDATION", `[${this.name}] an id is required`);
    }
  }
  async updateById(id, data) {
    this.requireId(id);
    return (await this.update({ id }, data))[0] ?? null;
  }
  /** Updates the first match, or creates a new row when nothing matches. */
  async upsert(where, data) {
    const all = await this.load(true);
    const found = all.find((l) => matches(l.row, where));
    if (found) {
      const { id: _ignored, ...rest } = data;
      this.assertKnown(rest, false);
      return (await this.applyUpdate(all, [found], rest))[0];
    }
    return this.create(data);
  }
  /* ------------------------------ delete ------------------------------ */
  /** Deletes all matching rows and returns how many were removed. */
  async delete(where) {
    const targets = (await this.load(true)).filter((l) => matches(l.row, where));
    if (!targets.length) return 0;
    await this.driver.remove(targets.map((t) => t.rowNum));
    this.invalidate();
    return targets.length;
  }
  async deleteById(id) {
    this.requireId(id);
    return await this.delete({ id }) > 0;
  }
  /* ------------------------------ join ------------------------------ */
  /** Joins this model with another one (also across spreadsheets). See `join`. */
  join(other, opts) {
    return join(this, other, opts);
  }
};

// src/util.ts
async function mapLimit(items, limit, fn) {
  const out = new Array(items.length);
  let next = 0;
  const worker = async () => {
    while (next < items.length) {
      const i = next++;
      out[i] = await fn(items[i], i);
    }
  };
  await Promise.all(
    Array.from({ length: Math.min(Math.max(limit, 1), items.length) }, worker)
  );
  return out;
}

// src/sharded.ts
var contains = (s, k) => (s.from === void 0 || k >= s.from) && (s.to === void 0 || k < s.to);
var ShardedModel = class {
  constructor(name, schema, opts, getApi) {
    this.name = name;
    const { partitionBy, shards, concurrency, ...modelOpts } = opts;
    const def = schema[partitionBy];
    const type = typeof def === "string" ? def : def?.type;
    if (type !== "date" && type !== "number") {
      throw new GSheetError("SCHEMA", `[${name}] partitionBy "${partitionBy}" must be a "date" or "number" field in the schema`);
    }
    if (!shards.length) throw new GSheetError("SCHEMA", `[${name}] at least one shard is required`);
    this.field = partitionBy;
    this.fieldType = type;
    this.limit = concurrency ?? 4;
    this.autoUpdate = Object.entries(schema).filter(([, d]) => typeof d !== "string" && d.auto === "update").map(([k]) => k);
    this.computed = Object.entries(schema).filter(([, d]) => typeof d !== "string" && (d.computed || d.formula !== void 0)).map(([k]) => k);
    this.fill = {
      auto: typeof def !== "string" && Boolean(def?.auto),
      default: typeof def === "string" ? void 0 : def?.default
    };
    const computedPartition = schema[partitionBy];
    if (typeof computedPartition !== "string" && (computedPartition?.computed || computedPartition?.formula !== void 0)) {
      throw new GSheetError("SCHEMA", `[${name}] partitionBy "${partitionBy}" cannot be a computed field`);
    }
    const bound = (v, what) => {
      if (v === void 0) return void 0;
      const k = toKey(v, type);
      if (k === null) throw new GSheetError("SCHEMA", `[${name}] invalid shard ${what}: ${String(v)}`);
      return k;
    };
    this.shards = shards.map((sd) => {
      let from = bound(sd.from, "from");
      let to = bound(sd.to, "to");
      if (sd.years) {
        if (type !== "date") throw new GSheetError("SCHEMA", `[${name}] "years" needs a date partition field`);
        const [y1, y2] = sd.years;
        from = Date.UTC(y1, 0, 1);
        to = y2 === null ? void 0 : Date.UTC(y2 + 1, 0, 1);
      }
      const label = sd.label ?? sd.spreadsheetId;
      const model = new Model(
        name,
        schema,
        { ...modelOpts, table: sd.table ?? modelOpts.table, sheet: sd.sheet ?? modelOpts.sheet, driver: sd.driver },
        () => getApi(sd.spreadsheetId)
      );
      return { spreadsheetId: sd.spreadsheetId, label, from, to, model };
    }).sort((a, b) => (a.from ?? -Infinity) - (b.from ?? -Infinity));
    for (let i = 0; i < this.shards.length; i++) {
      const s = this.shards[i];
      if (s.from !== void 0 && s.to !== void 0 && s.from >= s.to) {
        throw new GSheetError("SCHEMA", `[${name}] shard "${s.label}" has an empty range`);
      }
      const next = this.shards[i + 1];
      if (next && (s.to === void 0 || s.to > (next.from ?? -Infinity))) {
        throw new GSheetError("SCHEMA", `[${name}] shards "${s.label}" and "${next.label}" overlap`);
      }
    }
  }
  name;
  shards;
  field;
  fieldType;
  limit;
  autoUpdate;
  computed;
  /** How the partition field is filled on create when the input leaves it out. */
  fill;
  /* ------------------------------ routing ------------------------------ */
  key(v) {
    return toKey(v, this.fieldType);
  }
  shardFor(value) {
    const k = this.key(value);
    if (k === null) throw new GSheetError("VALIDATION", `[${this.name}] "${this.field}" is required to pick a spreadsheet`);
    const shard = this.shards.find((s) => contains(s, k));
    if (!shard) {
      const shown = value instanceof Date ? value.toISOString() : String(value);
      throw new GSheetError("SHARD", `[${this.name}] no spreadsheet covers ${this.field}=${shown}`);
    }
    return shard;
  }
  pick(where) {
    if (!where || typeof where === "function") return this.shards;
    const cond = where[this.field];
    if (cond === void 0) return this.shards;
    const checks = [];
    if (!isOperator(cond)) {
      const k = this.key(cond);
      if (k === null) return this.shards;
      checks.push((s) => contains(s, k));
    } else {
      const c = cond;
      const num = (v) => this.key(v);
      if (c.eq !== void 0 && num(c.eq) !== null) {
        const k = num(c.eq);
        checks.push((s) => contains(s, k));
      }
      if (Array.isArray(c.in)) {
        const ks = c.in.map(num);
        if (ks.every((k) => k !== null)) checks.push((s) => ks.some((k) => contains(s, k)));
      }
      for (const op of ["gt", "gte"]) {
        const k = c[op] === void 0 ? null : num(c[op]);
        if (k !== null) checks.push((s) => s.to === void 0 || k < s.to);
      }
      for (const op of ["lt", "lte"]) {
        const k = c[op] === void 0 ? null : num(c[op]);
        if (k !== null) {
          checks.push((s) => s.from === void 0 || (op === "lte" ? k >= s.from : k > s.from));
        }
      }
    }
    return checks.length ? this.shards.filter((s) => checks.every((f) => f(s))) : this.shards;
  }
  /** Which spreadsheets a query with this `where` would touch. Handy to check pruning. */
  shardsFor(where) {
    return this.pick(where).map(({ spreadsheetId, label }) => ({ spreadsheetId, label }));
  }
  /** "table" or "sheet" for each spreadsheet, in range order (undefined until connected). */
  get sources() {
    return this.shards.map((s) => ({ label: s.label, source: s.model.source }));
  }
  /** Connects every spreadsheet (creates missing tabs/tables, adds missing columns). */
  async sync() {
    await mapLimit(this.shards, this.limit, (s) => s.model.sync());
  }
  /** `model.arrange()` on every spreadsheet: the columns into schema order. */
  async arrange() {
    await mapLimit(this.shards, this.limit, (s) => s.model.arrange());
  }
  /** `model.check()` for every spreadsheet, read-only; each report names its shard. */
  async check() {
    return mapLimit(this.shards, this.limit, async (s) => ({ ...await s.model.check(), shard: s.label, spreadsheetId: s.spreadsheetId }));
  }
  /* ------------------------------ read ------------------------------ */
  async findMany(opts = {}) {
    const shards = this.pick(opts.where);
    if (shards.length === 1) return shards[0].model.findMany(opts);
    const lists = await mapLimit(
      shards,
      this.limit,
      (s) => s.model.findMany({ where: opts.where, fresh: opts.fresh })
    );
    const merged = sortRows(lists.flat(), opts.orderBy);
    const start = opts.offset ?? 0;
    return merged.slice(start, opts.limit != null ? start + opts.limit : void 0);
  }
  async findFirst(where) {
    for (const s of this.pick(where)) {
      const row = await s.model.findFirst(where);
      if (row) return row;
    }
    return null;
  }
  /** Scans newest to oldest. Pass a partition value as `hint` to read a single spreadsheet. */
  findById(id, hint) {
    return this.findByIdIn(id, hint).then((r) => r?.row ?? null);
  }
  async findByIdIn(id, hint) {
    const candidates = hint !== void 0 ? [this.shardFor(hint)] : [...this.shards].reverse();
    for (const shard of candidates) {
      const row = await shard.model.findById(id);
      if (row) return { shard, row };
    }
    return null;
  }
  async count(where) {
    const counts = await mapLimit(this.pick(where), this.limit, (s) => s.model.count(where));
    return counts.reduce((a, b) => a + b, 0);
  }
  /* ------------------------------ paging ------------------------------ */
  /**
   * Cursor paging over the spreadsheets, newest first by default.
   *
   * It reads only the newest spreadsheet until its rows are used up, then moves on to the
   * next one, so a "latest rows" screen costs one spreadsheet read and old years are never
   * touched unless the user keeps paging. Rows are ordered by the partition field, ties by id.
   *
   * The cursor is a position (not an offset), so rows added or removed between two calls do
   * not cause duplicates or gaps. Turn on the model `cache` to avoid re-reading the same
   * spreadsheet for every page.
   */
  async findPage(opts = {}) {
    const pageSize = opts.pageSize ?? 20;
    if (!Number.isInteger(pageSize) || pageSize < 1) {
      throw new GSheetError("VALIDATION", `[${this.name}] pageSize must be a positive integer`);
    }
    const order = opts.order ?? "desc";
    const fill = opts.fill ?? true;
    let shards = this.pick(opts.where);
    if (order === "desc") shards = [...shards].reverse();
    let start = 0;
    let after = null;
    if (opts.cursor) {
      const c = decodeCursor(opts.cursor, this.name);
      if (c.o !== order) {
        throw new GSheetError("VALIDATION", `[${this.name}] cursor was made with order "${c.o}", not "${order}"`);
      }
      start = shards.findIndex((sh) => sh.spreadsheetId === c.ss);
      if (start < 0) {
        throw new GSheetError("VALIDATION", `[${this.name}] cursor does not match the spreadsheets of this query`);
      }
      if (c.id !== null) after = { k: c.k, id: c.id };
    }
    const rows = [];
    const readShards = [];
    for (let i = start; i < shards.length; i++) {
      const shard = shards[i];
      readShards.push(shard.label);
      let list = await shard.model.findMany({
        where: opts.where,
        orderBy: [{ field: this.field, dir: order }, { field: "id" }],
        fresh: opts.fresh
      });
      if (i === start && after) {
        const pos = after;
        list = list.filter((r) => this.isAfter(r, pos, order));
      }
      const take = list.slice(0, pageSize - rows.length);
      rows.push(...take);
      if (list.length > take.length) {
        const last = take[take.length - 1];
        if (!last.id) {
          throw new GSheetError(
            "VALIDATION",
            `[${this.name}] findPage needs an id on every row it pages through. Fill the id column, or set healIds: true.`
          );
        }
        const cursor = encodeCursor({ o: order, ss: shard.spreadsheetId, k: this.key(last[this.field]), id: last.id });
        return { rows, cursor, hasMore: true, readShards };
      }
      const next = shards[i + 1];
      if (!next) return { rows, cursor: null, hasMore: false, readShards };
      if (rows.length >= pageSize || !fill && rows.length > 0) {
        const cursor = encodeCursor({ o: order, ss: next.spreadsheetId, k: null, id: null });
        return { rows, cursor, hasMore: true, readShards };
      }
    }
    return { rows, cursor: null, hasMore: false, readShards };
  }
  isAfter(row, pos, order) {
    const k = this.key(row[this.field]);
    if (k === null) return pos.k === null ? row.id > pos.id : true;
    if (pos.k === null) return false;
    if (k === pos.k) return row.id > pos.id;
    return order === "desc" ? k < pos.k : k > pos.k;
  }
  /** Walks all pages lazily. Stop early with `break` and the remaining spreadsheets are never read. */
  async *pages(opts = {}) {
    let cursor = null;
    do {
      const page = await this.findPage({ ...opts, cursor });
      if (page.rows.length) yield page.rows;
      cursor = page.cursor;
    } while (cursor);
  }
  /** The newest `limit` rows (default 20), reading as few spreadsheets as possible. */
  async findLatest(limit = 20, opts = {}) {
    return (await this.findPage({ ...opts, pageSize: limit, order: "desc" })).rows;
  }
  /* ------------------------------ create ------------------------------ */
  async create(data) {
    return (await this.createMany([data]))[0];
  }
  /**
   * Routes each item to its spreadsheet. Spreadsheets cannot share a transaction, so if one
   * spreadsheet fails after another succeeded, the earlier inserts stay.
   */
  async createMany(items) {
    return this.insertRouted(items);
  }
  /**
   * Same as `createMany`: given ids and values (including `auto` date fields) are kept as they are.
   * Handy to split an existing table over the shards.
   */
  async importMany(rows) {
    return this.insertRouted(rows);
  }
  async insertRouted(items) {
    const groups = /* @__PURE__ */ new Map();
    const now = /* @__PURE__ */ new Date();
    items.forEach((input, index) => {
      let item = input;
      if (input[this.field] === void 0) {
        const d = this.fill.default;
        const v = this.fill.auto ? now : typeof d === "function" ? d() : d;
        if (v !== void 0) item = { ...input, [this.field]: v };
      }
      const shard = this.shardFor(item[this.field]);
      const list = groups.get(shard);
      list ? list.push({ index, item }) : groups.set(shard, [{ index, item }]);
    });
    const out = new Array(items.length);
    await mapLimit([...groups], this.limit, async ([shard, list]) => {
      const rows = await shard.model.createMany(list.map((l) => l.item));
      rows.forEach((row, i) => out[list[i].index] = row);
    });
    return out;
  }
  /* ------------------------------ update ------------------------------ */
  async update(where, data) {
    return this.updateIn(this.pick(where), where, data);
  }
  async updateById(id, data, hint) {
    const found = await this.findByIdIn(id, hint);
    if (!found) return null;
    return (await this.updateIn([found.shard], { id }, data))[0] ?? null;
  }
  /**
   * Updating the partition field moves the row to the spreadsheet that now owns it:
   * it is inserted there first and deleted from the old one afterwards, so a failure
   * leaves a duplicate rather than losing data.
   */
  async updateIn(shards, where, data) {
    const patch = Object.fromEntries(Object.entries(data).filter(([, v]) => v !== void 0));
    if (!(this.field in patch)) {
      const lists = await mapLimit(shards, this.limit, (s) => s.model.update(where, patch));
      return lists.flat();
    }
    const target = this.shardFor(patch[this.field]);
    const ordered = [...shards].sort((a, b) => Number(b === target) - Number(a === target));
    const results = [];
    for (const shard of ordered) {
      if (shard === target) {
        results.push(...await shard.model.update(where, patch));
        continue;
      }
      const rows = await shard.model.findMany({ where, fresh: true });
      if (!rows.length) continue;
      const ids = new Set(rows.map((r) => r.id));
      const now = /* @__PURE__ */ new Date();
      const moved = await target.model.importMany(
        rows.map((r) => {
          const next = { ...r, ...patch };
          for (const k of this.autoUpdate) if (!(k in patch)) next[k] = now;
          for (const k of this.computed) delete next[k];
          return next;
        })
      );
      await shard.model.delete(((row) => ids.has(row.id)));
      results.push(...moved);
    }
    return results;
  }
  /**
   * `saveMany` routed by the partition field: each row is written to the spreadsheet that owns its value,
   * updated there when its id is found, added otherwise. A row added to a spreadsheet may still sit in the
   * one that owned its old value; that copy is deleted after the write, so a failure leaves a duplicate,
   * not a loss. `previous` names, by id, the partition value a row had before (`null`: the row is new),
   * so only that spreadsheet is searched; rows it does not name are looked for in every other one.
   */
  async saveMany(rows, opts = {}) {
    if (!rows.length) return [];
    const groups = /* @__PURE__ */ new Map();
    for (const row of rows) {
      const value = row[this.field];
      if (value === void 0 || value === null) {
        throw new GSheetError("VALIDATION", `[${this.name}] saveMany needs "${this.field}" on every row to route it`);
      }
      const shard = this.shardFor(value);
      groups.set(shard, [...groups.get(shard) ?? [], row]);
    }
    const saved = /* @__PURE__ */ new Map();
    const stale = /* @__PURE__ */ new Map();
    for (const [shard, list] of groups) {
      const result = await shard.model.saveSplit(list);
      for (const row of result.rows) saved.set(row.id, row);
      for (const id of result.created) {
        const before = opts.previous && id in opts.previous ? opts.previous[id] : void 0;
        if (before === null) continue;
        const candidates = before === void 0 ? this.shards : [this.shardFor(before)];
        for (const other of candidates) {
          if (other === shard) continue;
          stale.set(other, (stale.get(other) ?? /* @__PURE__ */ new Set()).add(id));
        }
      }
    }
    for (const [shard, ids] of stale) {
      await shard.model.delete(((row) => ids.has(row.id)));
    }
    return rows.map((row) => saved.get(row.id));
  }
  async upsert(where, data) {
    for (const shard of this.pick(where)) {
      const [found] = await shard.model.findMany({ where, limit: 1, fresh: true });
      if (found) {
        if (!found.id) {
          throw new GSheetError("VALIDATION", `[${this.name}] the matching row has no id, so it cannot be updated by upsert`);
        }
        const { id: _ignored, ...rest } = data;
        return (await this.updateIn([shard], { id: found.id }, rest))[0];
      }
    }
    return this.create(data);
  }
  /* ------------------------------ delete ------------------------------ */
  async delete(where) {
    const counts = await mapLimit(this.pick(where), this.limit, (s) => s.model.delete(where));
    return counts.reduce((a, b) => a + b, 0);
  }
  async deleteById(id, hint) {
    const found = await this.findByIdIn(id, hint);
    return found ? found.shard.model.deleteById(id) : false;
  }
  /* ------------------------------ join ------------------------------ */
  /** Joins with another model. The other side can be sharded too. See `join`. */
  join(other, opts) {
    return join(this, other, opts);
  }
};
var encodeCursor = (c) => Buffer.from(JSON.stringify(c)).toString("base64url");
function decodeCursor(cursor, model) {
  try {
    const c = JSON.parse(Buffer.from(cursor, "base64url").toString("utf8"));
    if ((c.o === "asc" || c.o === "desc") && typeof c.ss === "string") return c;
  } catch {
  }
  throw new GSheetError("VALIDATION", `[${model}] invalid cursor`);
}

// src/db.ts
var GSheetDB = class {
  constructor(opts = {}) {
    this.opts = opts;
    this.getSheets = lazySheets(opts);
  }
  opts;
  apis = /* @__PURE__ */ new Map();
  getSheets;
  /** API handle for one spreadsheet. All spreadsheets share a single Google login. */
  apiFor(spreadsheetId) {
    let api = this.apis.get(spreadsheetId);
    if (!api) {
      api = new SheetsApi({ ...this.opts, spreadsheetId }, this.getSheets);
      this.apis.set(spreadsheetId, api);
    }
    return api;
  }
  /** API handle for the default spreadsheet. */
  get api() {
    if (!this.opts.spreadsheetId) {
      throw new GSheetError(
        "CONFIG",
        "No default spreadsheetId. Pass one to GSheetDB or to the model."
      );
    }
    return this.apiFor(this.opts.spreadsheetId);
  }
  model(name, schema, opts = {}) {
    if ("partitionBy" in opts && opts.partitionBy) {
      if (opts.spreadsheetId) {
        throw new GSheetError(
          "CONFIG",
          `[${name}] "spreadsheetId" cannot be combined with "partitionBy"`
        );
      }
      const shards = opts.shards ?? this.opts.shards;
      if (!shards?.length) {
        throw new GSheetError(
          "CONFIG",
          `[${name}] "partitionBy" needs shards: pass \`shards\` to GSheetDB (or to this model)`
        );
      }
      return this.sharded(name, schema, {
        ...opts,
        shards,
        concurrency: opts.concurrency ?? this.opts.concurrency
      });
    }
    const id = opts.spreadsheetId ?? this.opts.spreadsheetId;
    return new Model(name, schema, opts, () => {
      if (!id)
        throw new GSheetError(
          "CONFIG",
          `[${name}] no spreadsheetId. Pass one to GSheetDB or to the model.`
        );
      return this.apiFor(id);
    });
  }
  /**
   * Reads many models ahead in as few requests as it can: the ranges of the models in one spreadsheet go out in one
   * `values.batchGet`, and each model keeps its rows for its next read (once, and only for `maxAgeMs`, 5 s by default).
   * A page that needs ten models spends one read request on their rows instead of ten. Sharded models read as usual
   * (their rows sit in several spreadsheets); a model with a fresh `cache` is left alone. Nothing changes for the
   * code that reads afterwards: `findMany` and the rest work the same, they just find the rows ready.
   */
  async readMany(models, opts = {}) {
    const maxAge = opts.maxAgeMs ?? 5e3;
    const plans = (await Promise.all(models.map((m) => m instanceof Model ? m.prefetch(maxAge) : null))).filter((p) => p !== null);
    const byApi = /* @__PURE__ */ new Map();
    for (const plan of plans) byApi.set(plan.api, [...byApi.get(plan.api) ?? [], plan]);
    await Promise.all(
      [...byApi].map(async ([api, group]) => {
        for (let i = 0; i < group.length; i += 100) {
          const part = group.slice(i, i + 100);
          const values = api.batchGetValues ? await api.batchGetValues(part.map((p) => p.range)) : await Promise.all(part.map((p) => api.getValues(p.range)));
          part.forEach((p, j) => p.take(values[j] ?? []));
        }
      })
    );
  }
  /**
   * Copies tabs from another spreadsheet (a report, a dashboard) into this one, with formats, charts and
   * pivot tables, and repairs the references copyTo breaks. See `CopySheetsOptions`.
   */
  copySheets(opts) {
    const to = opts.to ?? this.opts.spreadsheetId;
    if (!to) throw new GSheetError("CONFIG", "copySheets: no destination. Pass `to` or a default spreadsheetId.");
    return copySheets(this.apiFor(opts.from), this.apiFor(to), opts);
  }
  /**
   * Same as `db.model(name, schema, { partitionBy, shards })`, always with the shards given here.
   * Use it when this model has its own shard list.
   */
  sharded(name, schema, opts) {
    return new ShardedModel(name, schema, opts, (id) => this.apiFor(id));
  }
};
// Annotate the CommonJS export names for ESM import in node:
0 && (module.exports = {
  GSheetDB,
  GSheetError,
  Model,
  ShardedModel,
  SheetDriver,
  SheetsApi,
  TableDriver,
  cellRuns,
  isFormula,
  join,
  renderFormula,
  resolveDriver
});
//# sourceMappingURL=index.cjs.map