import { colLetter, quoteSheet } from "../a1.js";
import type { SheetMeta, SheetsApiLike, TableMeta } from "../client.js";
import { GSheetError } from "../errors.js";
import { moveColumnRequests } from "./arrange.js";
import { ROW_BUFFER, addColumnsRequest, addRowsRequest, isGridError } from "./grow.js";
import { cellRuns, isFormula, valueRanges, type Cell, type ColumnSpec, type DateFormat, type Driver, type RawRow, type RowUpdate } from "./driver.js";

// Dates get no column type: a DATE or DATE_TIME column always shows US month/day order, whatever
// the spreadsheet locale. They get a DATE_TIME cell format instead (see createTable), which follows the locale.
const COLUMN_TYPE = {
  string: "TEXT",
  number: "DOUBLE",
  boolean: "BOOLEAN",
  date: undefined,
  json: "TEXT",
} as const;

export function columnProperty(c: ColumnSpec, index: number) {
  const type = c.enum ? "DROPDOWN" : COLUMN_TYPE[c.type];
  return {
    columnIndex: index,
    columnName: c.name,
    ...(type ? { columnType: type } : {}),
    ...(c.enum
      ? {
          dataValidationRule: {
            condition: {
              type: "ONE_OF_LIST",
              values: c.enum.map((v) => ({ userEnteredValue: v })),
            },
          },
        }
      : {}),
  };
}

// formula cells are written afterwards with update(), once the row numbers are known
const cellData = (v: Cell) =>
  v === null || isFormula(v)
    ? {}
    : typeof v === "number"
      ? { userEnteredValue: { numberValue: v } }
      : typeof v === "boolean"
        ? { userEnteredValue: { boolValue: v } }
        : { userEnteredValue: { stringValue: v } };

export interface TableDriverConfig {
  tableName: string;
  tabName: string;
  /** false = the table does not exist yet and init() must create it. */
  existing: boolean;
}

/** Stores rows in a Google Sheets Table (header + typed columns + auto-expanding range). */
export class TableDriver implements Driver {
  readonly kind = "table" as const;
  readonly dateFormat: DateFormat = "serial";

  private tableId?: string;
  private meta?: TableMeta;
  /** Every sheet as of the last fetchMeta(): the dropdown sources are looked up here, with no extra read. */
  private sheets: SheetMeta[] = [];

  constructor(
    private readonly api: SheetsApiLike,
    private readonly cfg: TableDriverConfig,
  ) {}

  async init(columns: ColumnSpec[], { migrate }: { migrate: boolean }): Promise<string[]> {
    if (!this.cfg.existing) await this.createTable(columns);

    let meta = await this.fetchMeta();
    let header = await this.readHeader(meta);

    const missing = columns.filter((c) => !header.includes(c.name));
    if (missing.length) {
      if (!migrate) {
        throw new GSheetError(
          "SCHEMA",
          `Table "${this.cfg.tableName}" is missing column(s): ${missing.map((m) => m.name).join(", ")}`,
        );
      }
      await this.addColumns(meta, missing);
      meta = await this.fetchMeta();
      header = await this.readHeader(meta);
    }
    if (migrate || !this.cfg.existing) await this.syncDropdowns(columns, meta, header);
    return header;
  }

  async arrange(order: string[]): Promise<string[]> {
    const meta = await this.fetchMeta();
    const header = await this.readHeader(meta);
    const { requests, header: next } = moveColumnRequests(meta.range.sheetId, meta.range.startColumnIndex, header, order);
    if (requests.length) await this.api.batchUpdate(requests);
    this.meta = undefined;
    return next;
  }

  /**
   * Points every `dropdownFrom` column at its source column, as an A1 range (Google accepts only that
   * form through the API, not `=Table[Column]`). The Table's column properties are sent whole, so the
   * other columns' dropdowns are sent back too, with any `=Table[Column]` turned into A1 the same way.
   */
  private async syncDropdowns(columns: ColumnSpec[], meta: TableMeta, header: string[]) {
    const wanted = columns.filter((c) => c.dropdownFrom);
    if (!wanted.length) return;
    const tables = this.sheets.flatMap((s) => s.tables);
    const own = tables.find((t) => t.tableId === meta.tableId) ?? meta;

    const props = header.map((name, i) => {
      const found = own.columnProperties.find((p) => (p.columnIndex ?? 0) === i);
      return { ...(found ?? {}), columnIndex: i, columnName: found?.columnName ?? name };
    });
    let changed = false;
    for (const c of wanted) {
      const i = header.indexOf(c.name);
      if (i < 0) continue;
      const value = rangeOf(tables, c.dropdownFrom!.table, c.dropdownFrom!.column, this.cfg.tableName, c.name);
      const p = props[i]!;
      const current = p.dataValidationRule?.condition;
      if (p.columnType === "DROPDOWN" && current?.type === "ONE_OF_RANGE" && sameRange(current.values?.[0]?.userEnteredValue, value)) continue;
      props[i] = {
        columnIndex: i,
        columnName: p.columnName,
        columnType: "DROPDOWN",
        dataValidationRule: { condition: { type: "ONE_OF_RANGE", values: [{ userEnteredValue: value }] } },
      };
      changed = true;
    }
    if (!changed) return;
    for (const p of props) {
      const v = p.dataValidationRule?.condition;
      if (v?.type !== "ONE_OF_RANGE") continue;
      const ref = /^=\s*([^[\]]+)\[([^\]]+)\]\s*$/.exec(String(v.values?.[0]?.userEnteredValue ?? ""));
      if (ref) v.values = [{ userEnteredValue: rangeOf(tables, ref[1]!, ref[2]!, this.cfg.tableName, p.columnName) }];
    }
    await this.api.batchUpdate([{ updateTable: { table: { tableId: meta.tableId, columnProperties: props }, fields: "columnProperties" } }]);
  }

  private async createTable(columns: ColumnSpec[]) {
    const sheets = await this.api.listSheets();
    const tab = sheets.find((s) => s.title === this.cfg.tabName);
    const q = quoteSheet(this.cfg.tabName);
    let sheetId: number;

    if (tab) {
      sheetId = tab.sheetId;
      const grow = [];
      if (tab.columnCount !== undefined && columns.length > tab.columnCount) {
        grow.push(addColumnsRequest(sheetId, columns.length - tab.columnCount));
      }
      if (tab.rowCount !== undefined && tab.rowCount < 2) grow.push(addRowsRequest(sheetId, 2 - tab.rowCount));
      if (grow.length) await this.api.batchUpdate(grow);
      const first = await this.api.getValues(`${q}!1:1`);
      if (first[0]?.some((c) => c !== "" && c != null)) {
        throw new GSheetError(
          "SCHEMA",
          `Tab "${this.cfg.tabName}" already has data but no Table named "${this.cfg.tableName}". ` +
            `Use source: "sheet" (or "auto"), or convert the range to a table in Google Sheets first.`,
        );
      }
    } else {
      const res = await this.api.batchUpdate([
        {
          addSheet: {
            properties: {
              title: this.cfg.tabName,
              gridProperties: { columnCount: Math.max(26, columns.length) },
            },
          },
        },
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
              endRowIndex: 2, // header + one empty row; appendCells fills it first
              startColumnIndex: 0,
              endColumnIndex: columns.length,
            },
            columnProperties: columns.map(columnProperty),
          },
        },
      },
      // date columns: a locale-aware date and time format on every row below the header
      ...columns.flatMap((c, i) =>
        c.type === "date"
          ? [
              {
                repeatCell: {
                  range: { sheetId, startRowIndex: 1, startColumnIndex: i, endColumnIndex: i + 1 },
                  cell: { userEnteredFormat: { numberFormat: { type: "DATE_TIME" } } },
                  fields: "userEnteredFormat.numberFormat",
                },
              },
            ]
          : [],
      ),
    ]);
  }

  async currentHeader(): Promise<string[] | null> {
    let meta: TableMeta;
    try {
      meta = await this.fetchMeta();
    } catch (e) {
      if (e instanceof GSheetError && e.code === "SCHEMA") return null;
      throw e;
    }
    return this.readHeader(meta);
  }

  private async fetchMeta(): Promise<TableMeta> {
    const sheets = await this.api.listSheets();
    this.sheets = sheets;
    for (const s of sheets) {
      const t = s.tables.find((t) => (this.tableId ? t.tableId === this.tableId : t.name === this.cfg.tableName));
      if (t) {
        this.tableId = t.tableId;
        this.meta = t;
        return t;
      }
    }
    throw new GSheetError("SCHEMA", `Table "${this.cfg.tableName}" not found`);
  }

  private async readHeader(meta: TableMeta): Promise<string[]> {
    const r = meta.range;
    const q = quoteSheet(meta.sheetTitle);
    const row = r.startRowIndex + 1;
    const rows = await this.api.getValues(
      `${q}!${colLetter(r.startColumnIndex + 1)}${row}:${colLetter(r.endColumnIndex)}${row}`,
    );
    const fromCells = (rows[0] ?? []).map((c) => String(c ?? ""));
    if (fromCells.some(Boolean)) return fromCells;
    return [...meta.columnProperties]
      .sort((a, b) => a.columnIndex - b.columnIndex)
      .map((c) => String(c.columnName));
  }

  /**
   * Extends the table to the right to make room for new columns.
   *
   * Only the table `range` is updated. The definitions of the existing columns (dropdowns that point
   * at other tables, column types, ...) are not sent back, because Google rejects some of them in the
   * form it returns them (for example `=Person[Name]`). New columns get the default column type in Sheets.
   */
  private async addColumns(meta: TableMeta, missing: ColumnSpec[]) {
    const names = missing.map((m) => m.name).join(", ");
    try {
      const r = meta.range;
      const q = quoteSheet(meta.sheetTitle);
      // the table grows to the right: make sure the sheet has the columns for it
      const needCols = r.endColumnIndex + missing.length;
      if (meta.gridColumns !== undefined && needCols > meta.gridColumns) {
        await this.api.batchUpdate([addColumnsRequest(r.sheetId, needCols - meta.gridColumns)]);
      }
      await this.api.updateValues(
        `${q}!${colLetter(r.endColumnIndex + 1)}${r.startRowIndex + 1}`,
        [missing.map((m) => m.name)],
      );
      await this.api.batchUpdate([
        {
          updateTable: {
            table: {
              tableId: meta.tableId,
              range: { ...r, endColumnIndex: r.endColumnIndex + missing.length },
            },
            fields: "range",
          },
        },
      ]);
    } catch (err) {
      throw new GSheetError(
        "SCHEMA",
        `Could not add column(s) ${names} to Table "${this.cfg.tableName}": ${err instanceof Error ? err.message : String(err)}. ` +
          `Add the column(s) in Google Sheets yourself and set migrate: false, or point idColumn at a column you already have.`,
        { cause: err },
      );
    }
  }

  async readPlan(): Promise<{ range: string | null; rows(values: unknown[][]): RawRow[] }> {
    const meta = await this.fetchMeta();
    const r = meta.range;
    const firstRow = r.startRowIndex + 2; // 1-based, first row after the header
    const lastRow = r.endRowIndex - (meta.hasFooter ? 1 : 0); // 1-based, inclusive
    const rows = (values: unknown[][]) => values.map((v, i) => ({ rowNum: firstRow + i, values: v }));
    if (lastRow < firstRow) return { range: null, rows };
    const q = quoteSheet(meta.sheetTitle);
    return { range: `${q}!${colLetter(r.startColumnIndex + 1)}${firstRow}:${colLetter(r.endColumnIndex)}${lastRow}`, rows };
  }

  async read(): Promise<RawRow[]> {
    const plan = await this.readPlan();
    return plan.range ? plan.rows(await this.api.getValues(plan.range)) : [];
  }

  private width(meta: TableMeta) {
    return meta.range.endColumnIndex - meta.range.startColumnIndex;
  }

  async append(rows: Cell[][]): Promise<void> {
    if (!rows.length) return;
    const meta = this.meta ?? (await this.fetchMeta());
    const width = this.width(meta);
    const sheetId = meta.range.sheetId;

    // A new Table keeps one empty row (Google cannot append to a Table without body rows), and
    // appendCells always adds below it. Fill that row first, so the table has no blank row.
    // Only cells with a value are written: a formula that shows blank in that row stays.
    let r = meta.range;
    let bodyRows = r.endRowIndex - r.startRowIndex - 1 - (meta.hasFooter ? 1 : 0);
    if (bodyRows === 0 && !meta.hasFooter) {
      // header only (its last row was deleted): Google answers appendCells with a 500.
      // Give the table one empty body row again, then fill it like a new table.
      if (meta.gridRows !== undefined && r.endRowIndex + 1 > meta.gridRows) {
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
        const first = Array.from({ length: width }, (_, i) => rows[0]![i] ?? undefined);
        await this.api.batchUpdateValues(
          cellRuns(first.map((c) => (c === null || isFormula(c) ? undefined : c))).map(({ start, cells }) => {
            const from = r.startColumnIndex + start + 1;
            return {
              range: `${q}!${colLetter(from)}${rowNum}:${colLetter(from + cells.length - 1)}${rowNum}`,
              values: [cells],
            };
          }),
        );
        rows = rows.slice(1);
        if (!rows.length) return;
      }
    }

    // the table grows downwards: make sure the sheet has the rows for it
    const needRows = meta.range.endRowIndex + rows.length;
    if (meta.gridRows !== undefined && needRows > meta.gridRows) {
      await this.api.batchUpdate([addRowsRequest(sheetId, needRows - meta.gridRows + ROW_BUFFER)]);
    }

    const request = [
      {
        appendCells: {
          // Google drops the values when only tableId is given: sheetId is required too.
          sheetId,
          tableId: meta.tableId,
          rows: rows.map((r) => ({
            values: Array.from({ length: width }, (_, i) => cellData(r[i] ?? null)),
          })),
          fields: "userEnteredValue",
        },
      },
    ];
    try {
      await this.api.batchUpdate(request);
    } catch (err) {
      if (!isGridError(err)) throw err;
      // size unknown or changed by someone else: grow once and retry
      await this.api.batchUpdate([addRowsRequest(sheetId, rows.length + ROW_BUFFER)]);
      await this.api.batchUpdate(request);
    }
  }

  async update(rows: RowUpdate[]): Promise<void> {
    if (!rows.length) return;
    const meta = this.meta ?? (await this.fetchMeta());
    const r = meta.range;
    const q = quoteSheet(meta.sheetTitle);
    const width = this.width(meta);
    const { raw, formulas } = valueRanges(q, rows, width, r.startColumnIndex, colLetter);
    if (raw.length) await this.api.batchUpdateValues(raw);
    if (formulas.length) await this.api.batchUpdateValues(formulas, "USER_ENTERED");
  }

  async remove(rowNums: number[]): Promise<void> {
    if (!rowNums.length) return;
    const meta = this.meta ?? (await this.fetchMeta());
    const r = meta.range;
    let targets = [...new Set(rowNums)];

    // Emptying the table would leave only its header, and Google cannot append to that (500).
    // Keep the top row instead: clear its values but not its formulas (a formula row stays one).
    const top = r.startRowIndex + 2;
    const bodyRows = r.endRowIndex - r.startRowIndex - 1 - (meta.hasFooter ? 1 : 0);
    if (bodyRows > 0 && targets.length >= bodyRows && targets.includes(top)) {
      targets = targets.filter((n) => n !== top);
      await this.clearKeepingFormulas(meta, top);
    }
    if (!targets.length) return;

    // bottom-up so earlier row numbers stay valid
    const requests = targets
      .sort((a, b) => b - a)
      .map((rowNum) => ({
        deleteRange: {
          range: {
            sheetId: r.sheetId,
            startRowIndex: rowNum - 1,
            endRowIndex: rowNum,
            startColumnIndex: r.startColumnIndex,
            endColumnIndex: r.endColumnIndex,
          },
          shiftDimension: "ROWS",
        },
      }));
    await this.api.batchUpdate(requests);
  }

  private async clearKeepingFormulas(meta: TableMeta, rowNum: number) {
    const r = meta.range;
    const q = quoteSheet(meta.sheetTitle);
    const width = this.width(meta);
    const range = `${q}!${colLetter(r.startColumnIndex + 1)}${rowNum}:${colLetter(r.endColumnIndex)}${rowNum}`;
    const mask = (await this.api.formulaMask?.(range))?.[0] ?? [];
    const cells: (Cell | undefined)[] = Array.from({ length: width }, (_, i) => (mask[i] ? undefined : ""));
    await this.api.batchUpdateValues(
      cellRuns(cells).map(({ start, cells: run }) => {
        const from = r.startColumnIndex + start + 1;
        return {
          range: `${q}!${colLetter(from)}${rowNum}:${colLetter(from + run.length - 1)}${rowNum}`,
          values: [run],
        };
      }),
    );
  }
}

/** `'Tab'!$C$2:$C`: a Table column from its first data row down, as a dropdown source. */
function rangeOf(tables: TableMeta[], table: string, column: string, owner: string, field: string): string {
  const t = tables.find((x) => x.name === table);
  if (!t) throw new GSheetError("SCHEMA", `Table "${owner}", column "${field}": dropdownFrom table "${table}" not found`);
  const p = t.columnProperties.find((c) => c.columnName === column);
  if (!p) throw new GSheetError("SCHEMA", `Table "${owner}", column "${field}": table "${table}" has no column "${column}"`);
  const letter = colLetter(t.range.startColumnIndex + (p.columnIndex ?? 0) + 1);
  return `=${quoteSheet(t.sheetTitle)}!$${letter}$${t.range.startRowIndex + 2}:$${letter}`;
}

/** Google gives `='Tab'!$C$2:$C` back without the quotes when the title does not need them. */
const sameRange = (a: unknown, b: string) => {
  const plain = (v: string) => v.replace(/'((?:[^']|'')+)'!/g, (_m, t: string) => `${t.replace(/''/g, "'")}!`);
  return typeof a === "string" && plain(a) === plain(b);
};
