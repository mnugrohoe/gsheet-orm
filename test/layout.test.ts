import { describe, expect, it } from "vitest";
import { GSheetDB, TableDriver, type SheetMeta, type SheetsApiLike, type TableMeta } from "../src/index.js";
import { moveColumnRequests } from "../src/drivers/arrange.js";
import { copySheets } from "../src/copy.js";
import type { SheetsApi } from "../src/client.js";
import { MemoryDriver } from "../src/testing.js";

const db = new GSheetDB({ spreadsheetId: "x" });

describe("moveColumnRequests", () => {
  it("moves named columns to the front in order, others after, blanks last", () => {
    const { requests, header, from } = moveColumnRequests(5, 1, ["id", "b", "", "a", "x"], ["a", "b", "id"]);
    expect(header).toEqual(["a", "b", "id", "x", ""]);
    expect(from).toEqual([3, 1, 0, 4, 2]);
    // every move is to the left, in sheet coordinates (startColumnIndex 1)
    expect(requests).toEqual([
      { moveDimension: { source: { sheetId: 5, dimension: "COLUMNS", startIndex: 4, endIndex: 5 }, destinationIndex: 1 } },
      { moveDimension: { source: { sheetId: 5, dimension: "COLUMNS", startIndex: 3, endIndex: 4 }, destinationIndex: 2 } },
      { moveDimension: { source: { sheetId: 5, dimension: "COLUMNS", startIndex: 5, endIndex: 6 }, destinationIndex: 4 } },
    ]);
  });

  it("asks for nothing when the order is already right", () => {
    expect(moveColumnRequests(0, 0, ["a", "b", "z"], ["a", "b"]).requests).toEqual([]);
  });
});

describe("idPosition and arrange()", () => {
  const schema = { name: "string", amount: "number", total: { type: "number", computed: true } } as const;

  it("puts the id column last on a new sheet", async () => {
    const driver = new MemoryDriver();
    const M = db.model("m", schema, { driver, idPosition: "last" });
    await M.create({ name: "a", amount: 1 });
    expect(driver.header).toEqual(["name", "amount", "id"]);
  });

  it("reports the order in check() and fixes it with arrange(), data moving along", async () => {
    const driver = new MemoryDriver({
      header: ["id", "total", "other", "amount", "name"],
      rows: [["i1", 9, "keep", 5, "a"]],
    });
    const M = db.model("m", schema, { driver, idPosition: "last" });
    expect((await M.check()).ordered).toBe(false);
    expect(await M.arrange()).toEqual(["name", "amount", "total", "other", "id"]);
    expect(driver.rows[0]).toEqual(["a", 5, 9, "keep", "i1"]);
    expect((await M.check()).ordered).toBe(true);
    // reads and writes follow the new positions
    expect(await M.findMany()).toEqual([{ id: "i1", name: "a", amount: 5, total: 9 }]);
    await M.update({ id: "i1" }, { amount: 6 });
    expect(driver.rows[0]).toEqual(["a", 6, 9, "keep", "i1"]);
  });

  it("refuses to arrange with migrate off", async () => {
    const M = db.model("m", schema, { driver: new MemoryDriver({ header: ["id", "name", "amount"] }), migrate: false });
    await expect(M.arrange()).rejects.toThrow(/migrate/);
  });
});

describe("dropdownFrom", () => {
  it("only fits a plain string field", () => {
    expect(() => db.model("m", { n: { type: "number", dropdownFrom: { table: "c", column: "name" } } } as any)).toThrow(/dropdownFrom/);
  });

  const table = (over: Partial<TableMeta>): TableMeta => ({
    tableId: "t",
    name: "t",
    sheetTitle: "t",
    range: { sheetId: 1, startRowIndex: 0, endRowIndex: 3, startColumnIndex: 0, endColumnIndex: 3 },
    columnProperties: [],
    hasFooter: false,
    ...over,
  });

  class Api implements SheetsApiLike {
    requests: any[] = [];
    constructor(public sheets: SheetMeta[], private header: string[]) {}
    async listSheets() {
      return this.sheets;
    }
    async batchUpdate(requests: unknown[]) {
      this.requests.push(...requests);
      return {};
    }
    async getValues() {
      return [this.header];
    }
    async updateValues() {}
    async batchUpdateValues() {}
    async appendValues() {}
  }

  const category = table({
    tableId: "c",
    name: "category",
    sheetTitle: "Category Tab",
    range: { sheetId: 2, startRowIndex: 3, endRowIndex: 9, startColumnIndex: 1, endColumnIndex: 3 },
    columnProperties: [{ columnName: "app_id", columnType: "TEXT" }, { columnIndex: 1, columnName: "name", columnType: "TEXT" }],
  });

  it("points the column at the other table's column as an A1 range, keeping the other columns", async () => {
    const tx = table({
      tableId: "x",
      name: "transaction",
      sheetTitle: "transaction",
      columnProperties: [
        { columnName: "id", columnType: "TEXT" },
        { columnIndex: 1, columnName: "category", columnType: "TEXT" },
        { columnIndex: 2, columnName: "person", columnType: "DROPDOWN", dataValidationRule: { condition: { type: "ONE_OF_RANGE", values: [{ userEnteredValue: "=category[app_id]" }] } } },
      ],
    });
    const api = new Api([{ sheetId: 1, title: "transaction", tables: [tx] }, { sheetId: 2, title: "Category Tab", tables: [category] }], ["id", "category", "person"]);
    const driver = new TableDriver(api, { tableName: "transaction", tabName: "transaction", existing: true });
    await driver.init(
      [
        { name: "id", type: "string" },
        { name: "category", type: "string", dropdownFrom: { table: "category", column: "name" } },
        { name: "person", type: "string" },
      ],
      { migrate: true },
    );
    expect(api.requests).toHaveLength(1);
    const props = api.requests[0].updateTable.table.columnProperties;
    expect(props[1]).toEqual({
      columnIndex: 1,
      columnName: "category",
      columnType: "DROPDOWN",
      dataValidationRule: { condition: { type: "ONE_OF_RANGE", values: [{ userEnteredValue: "='Category Tab'!$C$5:$C" }] } },
    });
    // a structured reference Google would refuse is sent back as A1
    expect(props[2].dataValidationRule.condition.values[0].userEnteredValue).toBe("='Category Tab'!$B$5:$B");
    expect(props[0]).toMatchObject({ columnIndex: 0, columnName: "id", columnType: "TEXT" });
  });

  it("writes nothing when the dropdown is already right, or with migrate off", async () => {
    const tx = table({
      tableId: "x",
      name: "transaction",
      columnProperties: [
        { columnName: "id", columnType: "TEXT" },
        { columnIndex: 1, columnName: "category", columnType: "DROPDOWN", dataValidationRule: { condition: { type: "ONE_OF_RANGE", values: [{ userEnteredValue: "='Category Tab'!$C$5:$C" }] } } },
      ],
    });
    const cols = [
      { name: "id", type: "string" as const },
      { name: "category", type: "string" as const, dropdownFrom: { table: "category", column: "name" } },
    ];
    for (const migrate of [true, false]) {
      const api = new Api([{ sheetId: 1, title: "t", tables: [tx] }, { sheetId: 2, title: "Category Tab", tables: [category] }], ["id", "category"]);
      await new TableDriver(api, { tableName: "transaction", tabName: "t", existing: true }).init(cols, { migrate });
      expect(api.requests).toEqual([]);
    }
  });

  it("names a missing source table", async () => {
    const tx = table({ tableId: "x", name: "transaction" });
    const api = new Api([{ sheetId: 1, title: "t", tables: [tx] }], ["id", "category"]);
    const driver = new TableDriver(api, { tableName: "transaction", tabName: "t", existing: true });
    await expect(
      driver.init([{ name: "id", type: "string" }, { name: "category", type: "string", dropdownFrom: { table: "nope", column: "name" } }], { migrate: true }),
    ).rejects.toThrow(/"nope" not found/);
  });
});

describe("copySheets", () => {
  function fake(id: string, sheets: SheetMeta[], extra: Partial<Record<string, any>> = {}) {
    const log: { op: string; args: any }[] = [];
    let next = 100;
    const api = {
      spreadsheetId: id,
      log,
      listSheets: async () => sheets,
      batchUpdate: async (requests: any[]) => {
        log.push({ op: "batchUpdate", args: requests });
        if (requests.some((r) => r.addChart?.chart?.spec?.bad)) throw new Error("bad chart");
        return {};
      },
      batchUpdateValues: async (data: any, input: any) => log.push({ op: "values", args: { data, input } }),
      copySheetTo: async () => ({ sheetId: next++, title: "Copy of x" }),
      listSheetCharts: async () => new Map([[100, [{ chartId: 7, position: { overlayPosition: { anchorCell: { sheetId: 100, rowIndex: 2 } } } }]]]),
      ...extra,
    };
    return api as unknown as SheetsApi & { log: typeof log };
  }

  it("copies, renames, rewrites formulas from the source, maps sheet ids in pivots and charts", async () => {
    const src = fake("src", [
      { sheetId: 1, title: "Summary", tables: [] },
      { sheetId: 2, title: "Transaction", tables: [] },
    ], {
      getFormulas: async () => [["Title", "=SUM(Account[Amount IDR])"], ["=A1&B1", "=COUNT(Transaction!A:A)", "x"]],
      sheetDetails: async () => ({
        properties: { hidden: true },
        charts: [
          // reads only its own tab: copyTo keeps it as is
          { chartId: 4, spec: { title: "own", src: { sheetId: 1, startRowIndex: 0 } }, position: { overlayPosition: { anchorCell: { sheetId: 1 } } } },
          // reads Transaction: rebuilt, its copy (same place) replaced
          { chartId: 5, spec: { title: "c", src: { sheetId: 2, startRowIndex: 0 } }, position: { overlayPosition: { anchorCell: { sheetId: 1, rowIndex: 2 } } } },
          // reads sheet 0, which Google writes without a sheetId
          { chartId: 6, spec: { bad: true, src: { startRowIndex: 0 } }, position: { overlayPosition: { anchorCell: { sheetId: 1, rowIndex: 9 } } } },
        ],
        pivots: [{ row: 3, column: 4, pivotTable: { source: { sheetId: 2, startRowIndex: 0 } } }],
      }),
    });
    const dst = fake("dst", [
      { sheetId: 50, title: "transaction", tables: [] },
      { sheetId: 60, title: "Account Summary", tables: [] },
    ]);
    const seen: any[] = [];
    const result = await copySheets(src, dst, {
      from: "src",
      sheets: [{ sheet: "Summary", title: "Account Summary" }],
      sheetMap: { Transaction: "transaction" },
      replace: [["Account[Amount IDR]", "account[balance_idr]"], [/Transaction!/g, "transaction!"]],
      pivot: (p, at) => (seen.push({ p, at }), { ...p, rows: [] }),
      overwrite: true,
    });

    expect(result.sheets).toEqual([{ title: "Account Summary", sheetId: 100 }]);
    expect(result.formulas).toBe(3);
    const [rename] = dst.log.filter((l) => l.op === "batchUpdate");
    expect(rename!.args).toEqual([
      { deleteSheet: { sheetId: 60 } },
      { updateSheetProperties: { properties: { sheetId: 100, title: "Account Summary", hidden: true }, fields: "title,hidden" } },
    ]);
    const values = dst.log.find((l) => l.op === "values")!.args;
    expect(values.input).toBe("USER_ENTERED");
    expect(values.data).toEqual([
      { range: "'Account Summary'!B1:B1", values: [["=SUM(account[balance_idr])"]] },
      { range: "'Account Summary'!A2:B2", values: [["=A1&B1", "=COUNT(transaction!A:A)"]] },
    ]);
    expect(seen[0].p.source.sheetId).toBe(50);
    expect(seen[0].at).toEqual({ sheet: "Summary", row: 3, column: 4 });
    const updates = dst.log.filter((l) => l.op === "batchUpdate").map((l) => l.args[0]);
    expect(updates).toContainEqual({ updateCells: { start: { sheetId: 100, rowIndex: 3, columnIndex: 4 }, rows: [{ values: [{ pivotTable: { source: { sheetId: 50, startRowIndex: 0 }, rows: [] } }] }], fields: "pivotTable" } });
    const charts = dst.log.filter((l) => l.op === "batchUpdate" && l.args.some((r: any) => r.addChart)).map((l) => l.args);
    expect(charts[0]).toEqual([
      { deleteEmbeddedObject: { objectId: 7 } },
      { addChart: { chart: { spec: { title: "c", src: { sheetId: 50, startRowIndex: 0 } }, position: { overlayPosition: { anchorCell: { sheetId: 100, rowIndex: 2 } } } } } },
    ]);
    expect(charts).toHaveLength(2);
    expect(JSON.stringify(charts)).not.toContain("own");
    expect(result.skippedCharts).toEqual([{ sheet: "Account Summary", reason: "bad chart" }]);
  });

  it("lets a hook rewrite or keep a rebuilt chart, and drops lineSmoothing Google refuses", async () => {
    const chart = (title: string, chartType: string) => ({
      chartId: 5,
      spec: { title, basicChart: { chartType, lineSmoothing: true, src: { sheetId: 2, startColumnIndex: 3 } } },
      position: { overlayPosition: { anchorCell: { sheetId: 1, rowIndex: 2 } } },
    });
    const src = fake("src", [
      { sheetId: 1, title: "Summary", tables: [] },
      { sheetId: 2, title: "Account", tables: [] },
    ], {
      getFormulas: async () => [],
      sheetDetails: async () => ({ properties: {}, charts: [chart("area", "AREA"), chart("line", "LINE"), chart("keep", "BAR")], pivots: [] }),
    });
    const dst = fake("dst", [{ sheetId: 50, title: "account", tables: [] }]);
    const seen: string[] = [];
    await copySheets(src, dst, {
      from: "src",
      sheets: ["Summary"],
      sheetMap: { Account: "account" },
      chart: (c, at) => {
        seen.push(`${at.sheet}:${at.title(c.spec.basicChart.src.sheetId)}`);
        if (c.spec.title === "keep") return null;
        c.spec.basicChart.src.startColumnIndex = 5;
        return c;
      },
    });
    expect(seen).toEqual(["Summary:account", "Summary:account", "Summary:account"]);
    const added = dst.log.flatMap((l) => (l.op === "batchUpdate" ? l.args : [])).filter((r: any) => r.addChart).map((r: any) => r.addChart.chart.spec);
    expect(added).toEqual([
      { title: "area", basicChart: { chartType: "AREA", src: { sheetId: 50, startColumnIndex: 5 } } },
      { title: "line", basicChart: { chartType: "LINE", lineSmoothing: true, src: { sheetId: 50, startColumnIndex: 5 } } },
    ]);
  });

  it("gives a copied Table its source name back once the tab it replaces is gone", async () => {
    const range = (row: number) => ({ sheetId: 0, startRowIndex: row, endRowIndex: row + 5, startColumnIndex: 2, endColumnIndex: 4 });
    const table = (name: string, row: number) => ({ tableId: name, name, sheetTitle: "x", range: range(row), columnProperties: [], hasFooter: false });
    const src = fake("src", [{ sheetId: 1, title: "data", tables: [table("Cash", 29), table("Other", 70)] }], {
      getFormulas: async () => [],
      sheetDetails: async () => ({ properties: {}, charts: [], pivots: [] }),
    });
    // the copy (100) holds Cash_2, and Other where a Table named Other already lives elsewhere
    const dst = fake("dst", [
      { sheetId: 100, title: "Copy of data", tables: [table("Cash_2", 29), table("Other_2", 70)] },
      { sheetId: 7, title: "keep", tables: [table("Other", 0)] },
    ]);
    await copySheets(src, dst, { from: "src", sheets: ["data"] });
    const renames = dst.log.flatMap((l) => (l.op === "batchUpdate" ? l.args : [])).filter((r: any) => r.updateTable);
    expect(renames).toEqual([{ updateTable: { table: { tableId: "Cash_2", name: "Cash" }, fields: "name" } }]);
  });

  it("refuses to replace a tab unless asked", async () => {
    const src = fake("src", [{ sheetId: 1, title: "Summary", tables: [] }]);
    const dst = fake("dst", [{ sheetId: 60, title: "Summary", tables: [] }]);
    await expect(copySheets(src, dst, { from: "src", sheets: ["Summary"] })).rejects.toThrow(/overwrite/);
  });
});
