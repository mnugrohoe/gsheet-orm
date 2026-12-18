import { colLetter, quoteSheet } from "../a1.js";
import type { SheetsApiLike } from "../client.js";
import { GSheetError } from "../errors.js";
import { moveColumnRequests } from "./arrange.js";
import { ROW_BUFFER, addColumnsRequest, addRowsRequest, isGridError } from "./grow.js";
import { isFormula, valueRanges, type Cell, type ColumnSpec, type DateFormat, type Driver, type RawRow, type RowUpdate } from "./driver.js";

export interface SheetDriverConfig {
  tabName: string;
  /** false = the tab does not exist yet and init() must create it (when create is allowed). */
  existing: boolean;
  create: boolean;
}

/** Stores rows in a plain tab: header in row 1, data from row 2. */
export class SheetDriver implements Driver {
  readonly kind = "sheet" as const;
  readonly dateFormat: DateFormat = "iso";

  private sheetId?: number;
  private width = 0;

  constructor(
    private readonly api: SheetsApiLike,
    private readonly cfg: SheetDriverConfig,
  ) {}

  private get q() {
    return quoteSheet(this.cfg.tabName);
  }

  async currentHeader(): Promise<string[] | null> {
    const sheets = await this.api.listSheets();
    if (!sheets.some((s) => s.title === this.cfg.tabName)) return null;
    const first = await this.api.getValues(`${this.q}!1:1`);
    const header = (first[0] ?? []).map((c) => String(c ?? ""));
    while (header.length && !header[header.length - 1]) header.pop();
    return header;
  }

  async init(columns: ColumnSpec[], { migrate }: { migrate: boolean }): Promise<string[]> {
    const sheets = await this.api.listSheets();
    let tab = sheets.find((s) => s.title === this.cfg.tabName);

    if (!tab) {
      if (!this.cfg.create) throw new GSheetError("SCHEMA", `Tab "${this.cfg.tabName}" not found`);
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
      const sheetId: number = res.replies?.[0]?.addSheet?.properties?.sheetId;
      tab = { sheetId, title: this.cfg.tabName, tables: [], columnCount: Math.max(26, columns.length) };
    }
    this.sheetId = tab.sheetId;

    const first = await this.api.getValues(`${this.q}!1:1`);
    // keep blank header cells: they hold a column position, and dropping them shifts every column after
    const existing = (first[0] ?? []).map((c) => String(c ?? ""));
    while (existing.length && !existing[existing.length - 1]) existing.pop();
    const missing = columns.filter((c) => !existing.includes(c.name));

    if (missing.length && !migrate && existing.length) {
      throw new GSheetError(
        "SCHEMA",
        `Tab "${this.cfg.tabName}" is missing column(s): ${missing.map((m) => m.name).join(", ")}`,
      );
    }

    const header = [...existing, ...missing.map((m) => m.name)];
    if (missing.length) {
      // the header grows to the right: make sure the sheet has the columns for it
      if (tab.columnCount !== undefined && header.length > tab.columnCount) {
        await this.api.batchUpdate([addColumnsRequest(tab.sheetId, header.length - tab.columnCount)]);
      }
      await this.api.updateValues(`${this.q}!A1`, [header]);
    }
    this.width = header.length;
    return header;
  }

  async arrange(order: string[]): Promise<string[]> {
    const header = (await this.currentHeader()) ?? [];
    if (this.sheetId === undefined) {
      this.sheetId = (await this.api.listSheets()).find((s) => s.title === this.cfg.tabName)?.sheetId;
    }
    const { requests, header: next } = moveColumnRequests(this.sheetId!, 0, header, order);
    if (requests.length) await this.api.batchUpdate(requests);
    return next;
  }

  async readPlan(): Promise<{ range: string | null; rows(values: unknown[][]): RawRow[] }> {
    return { range: `${this.q}!A2:${colLetter(this.width)}`, rows: (values) => values.map((v, i) => ({ rowNum: i + 2, values: v })) };
  }

  async read(): Promise<RawRow[]> {
    const plan = await this.readPlan();
    return plan.range ? plan.rows(await this.api.getValues(plan.range)) : [];
  }

  async append(rows: Cell[][]): Promise<void> {
    if (!rows.length) return;
    // formula cells are written afterwards with update(), once the row numbers are known
    const values = rows.map((r) =>
      Array.from({ length: this.width }, (_, i) => {
        const c = r[i];
        return c == null || isFormula(c) ? "" : c;
      }),
    );
    try {
      await this.api.appendValues(`${this.q}!A1`, values);
    } catch (err) {
      if (!isGridError(err) || this.sheetId === undefined) throw err;
      // the sheet ran out of rows: add some and retry once
      await this.api.batchUpdate([addRowsRequest(this.sheetId, rows.length + ROW_BUFFER)]);
      await this.api.appendValues(`${this.q}!A1`, values);
    }
  }

  async update(rows: RowUpdate[]): Promise<void> {
    if (!rows.length) return;
    const { raw, formulas } = valueRanges(this.q, rows, this.width, 0, colLetter);
    if (raw.length) await this.api.batchUpdateValues(raw);
    if (formulas.length) await this.api.batchUpdateValues(formulas, "USER_ENTERED");
  }

  async remove(rowNums: number[]): Promise<void> {
    if (!rowNums.length) return;
    const requests = [...rowNums]
      .sort((a, b) => b - a)
      .map((rowNum) => ({
        deleteDimension: {
          range: { sheetId: this.sheetId, dimension: "ROWS", startIndex: rowNum - 1, endIndex: rowNum },
        },
      }));
    await this.api.batchUpdate(requests);
  }
}
