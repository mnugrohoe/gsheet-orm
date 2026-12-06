import { describe, expect, it, vi } from "vitest";
import { GSheetDB, Model, type SheetsApiLike, type TableMeta } from "../src/index.js";
import { MemoryDriver } from "../src/testing.js";

// model.check(): compares the spreadsheet with the schema and never writes.

const schema = {
  name: { type: "string", required: true },
  amount: "number",
  label: { type: "string", computed: true },
  total: { type: "number", formula: "=1+1" },
} as const;

/** A fake with spies on every write, and a tab or Table whose header is `header`. */
function fakeApi(opts: { header?: string[]; table?: boolean; tab?: boolean }) {
  const meta: TableMeta = {
    tableId: "t1",
    name: "items",
    sheetTitle: "Items",
    range: { sheetId: 1, startRowIndex: 0, endRowIndex: 3, startColumnIndex: 0, endColumnIndex: opts.header?.length ?? 1 },
    columnProperties: [],
    hasFooter: false,
  };
  const writes = { batchUpdate: vi.fn(), updateValues: vi.fn(), batchUpdateValues: vi.fn(), appendValues: vi.fn() };
  const api: SheetsApiLike = {
    listSheets: async () =>
      opts.tab === false && !opts.table
        ? []
        : [{ sheetId: 1, title: "items", tables: opts.table ? [{ ...meta, sheetTitle: "items" }] : [], columnCount: 26, rowCount: 100 }],
    getValues: async () => [opts.header ?? []],
    batchUpdate: async (r) => (writes.batchUpdate(r), {}),
    updateValues: async (...a) => void writes.updateValues(...a),
    batchUpdateValues: async (d) => void writes.batchUpdateValues(d),
    appendValues: async (...a) => void writes.appendValues(...a),
  };
  return { api, writes };
}

const noWrites = (writes: Record<string, ReturnType<typeof vi.fn>>) => {
  for (const spy of Object.values(writes)) expect(spy).not.toHaveBeenCalled();
};

describe("model.check()", () => {
  it("reports missing, computed and extra columns of a Table", async () => {
    const { api, writes } = fakeApi({ table: true, header: ["id", "name", "notes"] });
    const report = await new Model("items", schema, {}, () => api).check();
    expect(report).toEqual({
      model: "items",
      source: "table",
      missing: ["amount", "total"],
      missingComputed: ["label"],
      extra: ["notes"],
      ok: false,
      ordered: true,
    });
    noWrites(writes);
  });

  it("is ok when every written column exists in a plain tab", async () => {
    const { api, writes } = fakeApi({ header: ["id", "name", "amount", "total", ""] });
    const report = await new Model("items", schema, { source: "sheet" }, () => api).check();
    expect(report).toMatchObject({ source: "sheet", missing: [], missingComputed: ["label"], extra: [], ok: true });
    noWrites(writes);
  });

  it("reports a model with no Table or tab, and creates nothing", async () => {
    const { api, writes } = fakeApi({ tab: false });
    const report = await new Model("items", schema, {}, () => api).check();
    expect(report).toEqual({
      model: "items",
      source: null,
      missing: ["id", "name", "amount", "total"],
      missingComputed: ["label"],
      extra: [],
      ok: false,
      ordered: false,
    });
    noWrites(writes);
  });

  it("works on the memory driver", async () => {
    const db = new GSheetDB();
    const driver = new MemoryDriver({ header: ["id", "name", "amount", "total", "label"] });
    expect(await db.model("items", schema, { driver }).check()).toMatchObject({ ok: true, missing: [], extra: [] });
  });

  it("checks every shard of a sharded model", async () => {
    const db = new GSheetDB();
    const Orders = db.sharded(
      "orders",
      { date: { type: "date", required: true }, total: "number" },
      {
        partitionBy: "date",
        shards: [
          { spreadsheetId: "old", label: "2025", years: [2025, 2025], driver: new MemoryDriver({ header: ["id", "date", "total"] }) },
          { spreadsheetId: "new", label: "2026", years: [2026, null], driver: new MemoryDriver({ header: ["id", "date"] }) },
        ],
      },
    );
    const reports = await Orders.check();
    expect(reports.map((r) => [r.shard, r.spreadsheetId, r.ok, r.missing])).toEqual([
      ["2025", "old", true, []],
      ["2026", "new", false, ["total"]],
    ]);
  });
});
