import { sheets as createSheets, auth as googleAuth, type sheets_v4 } from "@googleapis/sheets";
import { GSheetError } from "./errors.js";

export interface ClientOptions {
  /** Default spreadsheet. Optional when every model passes its own (or uses shards). */
  spreadsheetId?: string;
  /** Service-account credentials. Defaults to env GOOGLE_SERVICE_ACCOUNT_EMAIL / GOOGLE_PRIVATE_KEY. */
  credentials?: { clientEmail: string; privateKey: string };
  /** Bring your own auth client (GoogleAuth, JWT, OAuth2Client...). Takes precedence over credentials. */
  auth?: unknown;
  /** Retry on 429 / 5xx with exponential backoff. Default { retries: 4, baseDelayMs: 500 }. */
  retry?: { retries?: number; baseDelayMs?: number } | false;
  /**
   * Stop waiting for one API request after this many milliseconds. Default 60000; `false` waits as long
   * as Google takes. A request that times out is not retried (a write may still have landed) and throws
   * GSheetError API.
   */
  timeoutMs?: number | false;
  /**
   * Called after every HTTP request to the Sheets API, retries included (each one counts against
   * Google's per-minute quota): to count reads and writes, watch 429s, or time requests. An error
   * thrown here is ignored.
   */
  onRequest?: (event: RequestEvent) => void;
  /**
   * Reuse a spreadsheet's layout (its tabs and Tables, one `listSheets` read) for this many milliseconds.
   * Every read of a Table needs the layout, since its row range grows, so a job that reads many Tables of one
   * spreadsheet spends most of its read quota on it. Any write through this client forgets the layout at
   * once; a hand edit that adds or moves rows can be missed for up to this long. Default 0: fetched on
   * every read, though reads running at the same time share one request.
   */
  metaTtlMs?: number;
}

/** One HTTP request to the Sheets API, as `ClientOptions.onRequest` sees it. */
export interface RequestEvent {
  spreadsheetId: string;
  /** The SheetsApi method, such as "getValues" or "batchUpdate". */
  method: string;
  /** Google counts read and write requests against separate per-minute quotas. */
  kind: "read" | "write";
  /** 0 for the first try, 1 for the first retry, and so on. */
  attempt: number;
  /** The HTTP status: 200 on success, 429 when over quota; undefined for a network error or a timeout. */
  status: number | undefined;
  /** How long the request took, in milliseconds. */
  ms: number;
}

/** The default of `ClientOptions.timeoutMs`. */
export const DEFAULT_TIMEOUT_MS = 60_000;

/** Whether an error is a request that ran out of time (a reset connection is retried instead). */
export function isTimeout(err: any): boolean {
  if (err?.code === "ETIMEDOUT") return false;
  return err?.name === "TimeoutError" || err?.name === "AbortError" || /\btimed? ?out\b|timeout of \d+/i.test(String(err?.message ?? ""));
}

export interface TableRange {
  sheetId: number;
  startRowIndex: number;
  endRowIndex: number;
  startColumnIndex: number;
  endColumnIndex: number;
}

export interface TableMeta {
  tableId: string;
  name: string;
  sheetTitle: string;
  range: TableRange;
  columnProperties: any[];
  hasFooter: boolean;
  /** Size of the sheet grid the table sits on (rows / columns), when known. */
  gridRows?: number;
  gridColumns?: number;
}

export interface SheetMeta {
  sheetId: number;
  title: string;
  tables: TableMeta[];
  /** Size of the grid, when known. A sheet cannot hold data outside of it. */
  rowCount?: number;
  columnCount?: number;
}

/** The slice of the Sheets API this library uses. Implemented by SheetsApi; fakeable in tests. */
export interface SheetsApiLike {
  listSheets(): Promise<SheetMeta[]>;
  batchUpdate(requests: unknown[]): Promise<any>;
  getValues(range: string): Promise<unknown[][]>;
  /** Optional: many ranges in one request (`db.readMany`); one array of rows per range, in order. */
  batchGetValues?(ranges: string[]): Promise<unknown[][][]>;
  updateValues(range: string, values: unknown[][]): Promise<void>;
  /** `input` "USER_ENTERED" parses the values like typing (used for formulas only). Default "RAW". */
  batchUpdateValues(data: { range: string; values: unknown[][] }[], input?: "RAW" | "USER_ENTERED"): Promise<void>;
  appendValues(range: string, values: unknown[][]): Promise<void>;
  /**
   * Optional: which cells of a range hold a formula (true) rather than a value. Rendered values cannot
   * tell `=1+1` from the text "=1+1". Used to keep formulas when a Table's last row is emptied.
   */
  formulaMask?(range: string): Promise<boolean[][]>;
}

const RETRYABLE = new Set([408, 429, 500, 502, 503, 504]);

function statusOf(err: any): number | undefined {
  const s = err?.response?.status ?? err?.status ?? err?.code;
  return typeof s === "number" ? s : typeof s === "string" && /^\d+$/.test(s) ? Number(s) : undefined;
}

/**
 * Wait before a retry. Sheets quotas are per minute (for example 60 reads per minute per user), so a
 * 429 waits much longer than other errors: the Retry-After header when Google sends one, else
 * 10 x baseDelayMs doubled each time, at most 30 s (default: 5 s, 10 s, 20 s, 30 s, just over a minute).
 */
export function retryDelay(status: number | undefined, err: any, attempt: number, baseDelayMs: number): number {
  const jitter = 0.75 + Math.random() * 0.5;
  if (status === 429) {
    const header = err?.response?.headers?.["retry-after"];
    const seconds = Number(header);
    if (header != null && Number.isFinite(seconds) && seconds >= 0) return seconds * 1000;
    return Math.min(30_000, baseDelayMs * 10 * 2 ** attempt) * jitter;
  }
  return baseDelayMs * 2 ** attempt * jitter;
}

export type SheetsGetter = () => sheets_v4.Sheets;

/** Builds the Google client once and shares it, so many spreadsheets reuse one login. */
export function lazySheets(opts: Pick<ClientOptions, "credentials" | "auth" | "timeoutMs">): SheetsGetter {
  let api: sheets_v4.Sheets | undefined;
  return () => {
    if (api) return api;
    let authClient = opts.auth;
    if (!authClient) {
      const email = opts.credentials?.clientEmail ?? process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL;
      const key = (opts.credentials?.privateKey ?? process.env.GOOGLE_PRIVATE_KEY ?? "").replace(/\\n/g, "\n");
      if (!email || !key) {
        throw new GSheetError(
          "CONFIG",
          "Missing Google credentials. Pass `credentials`/`auth`, or set GOOGLE_SERVICE_ACCOUNT_EMAIL and GOOGLE_PRIVATE_KEY.",
        );
      }
      authClient = new googleAuth.JWT({
        email,
        key,
        scopes: ["https://www.googleapis.com/auth/spreadsheets"],
      });
    }
    const timeout = opts.timeoutMs === false ? undefined : (opts.timeoutMs ?? DEFAULT_TIMEOUT_MS);
    api = createSheets({ version: "v4", auth: authClient as any, ...(timeout ? { timeout } : {}) });
    return api;
  };
}

const toGridRange = (r: any, sheetId: number): TableRange => ({
  sheetId,
  startRowIndex: r?.startRowIndex ?? 0,
  endRowIndex: r?.endRowIndex ?? 0,
  startColumnIndex: r?.startColumnIndex ?? 0,
  endColumnIndex: r?.endColumnIndex ?? 0,
});

export class SheetsApi implements SheetsApiLike {
  readonly spreadsheetId: string;
  private getSheets: SheetsGetter;
  private retries: number;
  private baseDelayMs: number;
  private onRequest: ClientOptions["onRequest"];
  private metaTtlMs: number;
  private layout?: { at: number; done: boolean; value: Promise<SheetMeta[]> };

  constructor(opts: ClientOptions & { spreadsheetId: string }, shared?: SheetsGetter) {
    this.spreadsheetId = opts.spreadsheetId;
    this.getSheets = shared ?? lazySheets(opts);
    const r = opts.retry === false ? { retries: 0 } : (opts.retry ?? {});
    this.retries = r.retries ?? 4;
    this.baseDelayMs = (r as any).baseDelayMs ?? 500;
    this.onRequest = opts.onRequest;
    this.metaTtlMs = opts.metaTtlMs ?? 0;
  }

  private report(method: string, kind: "read" | "write", attempt: number, status: number | undefined, start: number): void {
    if (!this.onRequest) return;
    try {
      this.onRequest({ spreadsheetId: this.spreadsheetId, method, kind, attempt, status, ms: Date.now() - start });
    } catch {
      // a counter must never break a request
    }
  }

  private get api(): sheets_v4.Sheets {
    return this.getSheets();
  }

  private async call<T>(method: string, kind: "read" | "write", fn: () => Promise<T>): Promise<T> {
    // a write may change the layout: the next read fetches it again
    if (kind === "write") this.layout = undefined;
    for (let attempt = 0; ; attempt++) {
      const start = Date.now();
      try {
        const result = await fn();
        this.report(method, kind, attempt, 200, start);
        return result;
      } catch (err: any) {
        if (err instanceof GSheetError) throw err; // e.g. CONFIG: never retry or re-wrap
        this.report(method, kind, attempt, statusOf(err), start);
        if (isTimeout(err)) {
          throw new GSheetError("API", "Google Sheets did not answer in time; the request may still have been applied", {
            cause: err,
          });
        }
        const status = statusOf(err);
        const network = ["ECONNRESET", "ETIMEDOUT", "EAI_AGAIN"].includes(err?.code);
        if (attempt < this.retries && ((status && RETRYABLE.has(status)) || network)) {
          const delay = retryDelay(status, err, attempt, this.baseDelayMs);
          await new Promise((res) => setTimeout(res, delay));
          continue;
        }
        const detail = err?.response?.data?.error?.message ?? err?.message ?? String(err);
        throw new GSheetError("API", `Google Sheets API error${status ? ` (${status})` : ""}: ${detail}`, { cause: err });
      }
    }
  }

  async listSheets(): Promise<SheetMeta[]> {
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
      if (this.layout === entry) this.layout = undefined;
      throw err;
    }
  }

  private async fetchSheets(): Promise<SheetMeta[]> {
    const res = await this.call("listSheets", "read", () =>
      this.api.spreadsheets.get({
        spreadsheetId: this.spreadsheetId,
        fields: "sheets(properties(sheetId,title,gridProperties(rowCount,columnCount)),tables)",
      }),
    );
    return (res.data.sheets ?? []).map((s: any) => {
      const sheetId: number = s.properties?.sheetId ?? 0;
      const title: string = s.properties?.title ?? "";
      const rowCount: number | undefined = s.properties?.gridProperties?.rowCount ?? undefined;
      const columnCount: number | undefined = s.properties?.gridProperties?.columnCount ?? undefined;
      const tables: TableMeta[] = (s.tables ?? []).map((t: any) => ({
        tableId: t.tableId,
        name: t.name,
        sheetTitle: title,
        range: toGridRange(t.range, sheetId),
        columnProperties: t.columnProperties ?? [],
        hasFooter: Boolean(t.rowsProperties?.footerColorStyle),
        gridRows: rowCount,
        gridColumns: columnCount,
      }));
      return { sheetId, title, tables, rowCount, columnCount };
    });
  }

  async batchUpdate(requests: unknown[]): Promise<any> {
    const res = await this.call("batchUpdate", "write", () =>
      this.api.spreadsheets.batchUpdate({
        spreadsheetId: this.spreadsheetId,
        requestBody: { requests: requests as any[] },
      }),
    );
    return res.data;
  }

  async getValues(range: string): Promise<unknown[][]> {
    const res = await this.call("getValues", "read", () =>
      this.api.spreadsheets.values.get({
        spreadsheetId: this.spreadsheetId,
        range,
        valueRenderOption: "UNFORMATTED_VALUE",
      }),
    );
    return (res.data.values as unknown[][] | undefined) ?? [];
  }

  /** Many ranges in one read request: one array of rows per range, in the order asked. */
  async batchGetValues(ranges: string[]): Promise<unknown[][][]> {
    if (!ranges.length) return [];
    const res = await this.call("batchGetValues", "read", () =>
      this.api.spreadsheets.values.batchGet({
        spreadsheetId: this.spreadsheetId,
        ranges,
        valueRenderOption: "UNFORMATTED_VALUE",
      }),
    );
    const found = (res.data.valueRanges ?? []) as { values?: unknown[][] }[];
    return ranges.map((_, i) => found[i]?.values ?? []);
  }

  async updateValues(range: string, values: unknown[][]): Promise<void> {
    await this.call("updateValues", "write", () =>
      this.api.spreadsheets.values.update({
        spreadsheetId: this.spreadsheetId,
        range,
        valueInputOption: "RAW",
        requestBody: { values: values as any[][] },
      }),
    );
  }

  async batchUpdateValues(
    data: { range: string; values: unknown[][] }[],
    input: "RAW" | "USER_ENTERED" = "RAW",
  ): Promise<void> {
    if (!data.length) return;
    await this.call("batchUpdateValues", "write", () =>
      this.api.spreadsheets.values.batchUpdate({
        spreadsheetId: this.spreadsheetId,
        requestBody: { valueInputOption: input, data: data as any[] },
      }),
    );
  }

  async formulaMask(range: string): Promise<boolean[][]> {
    const res = await this.call("formulaMask", "read", () =>
      this.api.spreadsheets.get({
        spreadsheetId: this.spreadsheetId,
        ranges: [range],
        includeGridData: true,
        fields: "sheets(data(rowData(values(userEnteredValue(formulaValue)))))",
      }),
    );
    const rows = res.data.sheets?.[0]?.data?.[0]?.rowData ?? [];
    return rows.map((r: any) => (r.values ?? []).map((v: any) => v?.userEnteredValue?.formulaValue != null));
  }

  /** Copies one tab, with its formats and charts, to the end of another spreadsheet (copyTo). */
  async copySheetTo(sheetId: number, destinationSpreadsheetId: string): Promise<{ sheetId: number; title: string }> {
    const res = await this.call("copySheetTo", "write", () =>
      this.api.spreadsheets.sheets.copyTo({
        spreadsheetId: this.spreadsheetId,
        sheetId,
        requestBody: { destinationSpreadsheetId },
      }),
    );
    return { sheetId: res.data.sheetId ?? 0, title: res.data.title ?? "" };
  }

  /** The charts on each tab (id and position), by sheet id. */
  async listSheetCharts(): Promise<Map<number, { chartId: number; position: any }[]>> {
    const res = await this.call("listSheetCharts", "read", () =>
      this.api.spreadsheets.get({ spreadsheetId: this.spreadsheetId, fields: "sheets(properties.sheetId,charts(chartId,position))" }),
    );
    return new Map(
      (res.data.sheets ?? []).map((s: any) => [s.properties?.sheetId ?? 0, (s.charts ?? []).map((c: any) => ({ chartId: c.chartId as number, position: c.position }))]),
    );
  }

  /** A range as typed: formulas as text (in the spreadsheet's locale), other cells as their values. */
  async getFormulas(range: string): Promise<unknown[][]> {
    const res = await this.call("getFormulas", "read", () =>
      this.api.spreadsheets.values.get({ spreadsheetId: this.spreadsheetId, range, valueRenderOption: "FORMULA" }),
    );
    return (res.data.values as unknown[][] | undefined) ?? [];
  }

  /** One tab's properties, charts and pivot tables (with the cell each pivot table starts in). */
  async sheetDetails(title: string): Promise<{
    properties: any;
    charts: any[];
    pivots: { row: number; column: number; pivotTable: any }[];
  }> {
    const res = await this.call("sheetDetails", "read", () =>
      this.api.spreadsheets.get({
        spreadsheetId: this.spreadsheetId,
        ranges: [quoteTitle(title)],
        includeGridData: true,
        fields: "sheets(properties,charts,data(startRow,startColumn,rowData(values(pivotTable))))",
      }),
    );
    const s: any = res.data.sheets?.[0] ?? {};
    const pivots: { row: number; column: number; pivotTable: any }[] = [];
    for (const d of s.data ?? []) {
      (d.rowData ?? []).forEach((r: any, i: number) =>
        (r.values ?? []).forEach((v: any, j: number) => {
          if (v?.pivotTable) pivots.push({ row: (d.startRow ?? 0) + i, column: (d.startColumn ?? 0) + j, pivotTable: v.pivotTable });
        }),
      );
    }
    return { properties: s.properties ?? {}, charts: s.charts ?? [], pivots };
  }

  async appendValues(range: string, values: unknown[][]): Promise<void> {
    await this.call("appendValues", "write", () =>
      this.api.spreadsheets.values.append({
        spreadsheetId: this.spreadsheetId,
        range,
        valueInputOption: "RAW",
        insertDataOption: "INSERT_ROWS",
        requestBody: { values: values as any[][] },
      }),
    );
  }
}

const quoteTitle = (title: string): string => `'${title.replace(/'/g, "''")}'`;
