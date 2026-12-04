import { describe, expect, it, vi } from "vitest";
import {
  GSheetDB,
  SheetDriver,
  TableDriver,
  cellRuns,
  type SheetsApiLike,
  type TableMeta,
} from "../src/index.js";
import { MemoryDriver } from "../src/testing.js";

const db = new GSheetDB();

/** Minimal fake that records batchUpdateValues calls. */
function fakeApi(table?: Partial<TableMeta>, header: string[] = ["a", "b", "c"]) {
  const writes: { range: string; values: unknown[][] }[][] = [];
  const meta: TableMeta = {
    tableId: "t1",
    name: "items",
    sheetTitle: "Items",
    range: { sheetId: 1, startRowIndex: 0, endRowIndex: 5, startColumnIndex: 1, endColumnIndex: 4 },
    columnProperties: [],
    hasFooter: false,
    ...table,
  };
  const api: SheetsApiLike = {
    listSheets: async () => [{ sheetId: 1, title: "Items", tables: [meta], columnCount: 26, rowCount: 100 }],
    batchUpdate: async () => ({}),
    getValues: async () => [header],
    updateValues: async () => {},
    batchUpdateValues: async (data) => {
      writes.push(data);
    },
    appendValues: async () => {},
  };
  return { api, writes };
}

describe("cellRuns", () => {
  it("splits a row into contiguous written runs", () => {
    expect(cellRuns([1, undefined, "x", null, undefined, undefined, true])).toEqual([
      { start: 0, cells: [1] },
      { start: 2, cells: ["x", null] },
      { start: 6, cells: [true] },
    ]);
    expect(cellRuns([undefined, undefined])).toEqual([]);
  });
});

describe("drivers write only the given cells", () => {
  it("table: one range per run, offset by the table's first column, null clears", async () => {
    const { api, writes } = fakeApi();
    const d = new TableDriver(api, { tableName: "items", tabName: "Items", existing: true });
    await d.init([{ name: "a", type: "string" }], { migrate: false });
    await d.update([{ rowNum: 3, values: ["x", undefined, null] }]);
    expect(writes[0]).toEqual([
      { range: "'Items'!B3:B3", values: [["x"]] },
      { range: "'Items'!D3:D3", values: [[""]] },
    ]);
  });

  it("sheet: one range per run from column A", async () => {
    const { api, writes } = fakeApi();
    const d = new SheetDriver(api, { tabName: "Items", existing: true, create: false });
    await d.init([{ name: "a", type: "string" }], { migrate: false });
    await d.update([{ rowNum: 7, values: [undefined, 2, 3] }]);
    expect(writes[0]).toEqual([{ range: "'Items'!B7:C7", values: [[2, 3]] }]);
  });

  it("a row with nothing to write sends no range", async () => {
    const { api, writes } = fakeApi();
    const d = new SheetDriver(api, { tabName: "Items", existing: true, create: false });
    await d.init([{ name: "a", type: "string" }], { migrate: false });
    await d.update([{ rowNum: 2, values: [undefined, undefined] }]);
    expect(writes).toHaveLength(0); // no call at all
  });
});

describe("partial writes in the model", () => {
  it("update writes only the changed fields and the 'update' timestamp", async () => {
    const driver = new MemoryDriver({
      header: ["id", "name", "amount", "total", "updatedAt"],
      rows: [["r1", "a", 1, "=C2*2", "2020-01-01T00:00:00.000Z"]],
    });
    const spy = vi.spyOn(driver, "update");
    const M = db.model(
      "t",
      { name: "string", amount: "number", updatedAt: { type: "date", auto: "update" } },
      { driver },
    );
    await M.updateById("r1", { amount: 5 });
    const values = spy.mock.calls[0]![0][0]!.values;
    expect(values[0]).toBeUndefined(); // id
    expect(values[1]).toBeUndefined(); // name, not changed
    expect(values[2]).toBe(5);
    expect(values[3]).toBeUndefined(); // not in the schema: never written
    expect(typeof values[4]).toBe("string");
    expect(driver.rows[0]).toEqual(["r1", "a", 5, "=C2*2", values[4]]);
  });

  it("a concurrent change to another field of the same row survives", async () => {
    const driver = new MemoryDriver({ header: ["id", "name", "amount"], rows: [["r1", "a", 1]] });
    const M = db.model("t", { name: "string", amount: "number" }, { driver });
    const read = driver.read.bind(driver);
    // someone edits "name" in the sheet right after the model read the row
    vi.spyOn(driver, "read").mockImplementationOnce(async () => {
      const rows = await read();
      driver.rows[0]![1] = "edited by hand";
      return rows;
    });
    await M.updateById("r1", { amount: 2 });
    expect(driver.rows[0]).toEqual(["r1", "edited by hand", 2]);
  });
});

describe("computed fields", () => {
  const schema = {
    name: { type: "string", required: true },
    account_app_id: "string",
    account_name: { type: "string", computed: true },
    balance: { type: "number", computed: true },
  } as const;

  it("are read, never added to the header, and missing ones read as null", async () => {
    const driver = new MemoryDriver({
      header: ["id", "name", "account_app_id", "account_name"],
      rows: [["r1", "x", "acc1", "Mandiri"]],
    });
    const M = db.model("t", schema, { driver });
    const row = (await M.findById("r1"))!;
    expect(row.account_name).toBe("Mandiri");
    expect(row.balance).toBeNull();
    expect(driver.header).toEqual(["id", "name", "account_app_id", "account_name"]);
  });

  it("are left empty on create and untouched on update", async () => {
    const driver = new MemoryDriver({
      header: ["id", "name", "account_app_id", "account_name"],
      rows: [["r1", "x", "acc1", "=LOOKUP()"]],
    });
    const M = db.model("t", schema, { driver });
    await M.updateById("r1", { name: "y", account_app_id: "acc2" });
    expect(driver.rows[0]).toEqual(["r1", "y", "acc2", "=LOOKUP()"]);
    const created = await M.create({ name: "z" });
    expect(driver.rows[1]).toEqual([created.id, "z", null, null]);
  });

  it("are rejected in create and update input", async () => {
    const M = db.model("t", schema, { driver: new MemoryDriver() });
    await expect(M.create({ name: "a", balance: 1 } as any)).rejects.toMatchObject({ code: "VALIDATION" });
    const r = await M.create({ name: "a" });
    await expect(M.updateById(r.id, { account_name: "x" } as any)).rejects.toMatchObject({ code: "VALIDATION" });
  });

  it("cannot be required, unique, defaulted or auto", () => {
    for (const bad of [
      { type: "string", computed: true, required: true },
      { type: "string", computed: true, unique: true },
      { type: "string", computed: true, default: "x" },
      { type: "date", computed: true, auto: "update" },
    ]) {
      // matched by message: instanceof GSheetError is flaky across vitest workers on Windows
      expect(() => db.model("t", { f: bad as any }, { driver: new MemoryDriver() })).toThrow(/is computed/);
    }
  });

  it("are typed as read-only: not in CreateInput or UpdateInput", async () => {
    const M = db.model("t", schema, { driver: new MemoryDriver() });
    // @ts-expect-error computed fields are not accepted
    await M.create({ name: "a", balance: 1 }).catch(() => {});
    const r = await M.create({ name: "b" });
    const n: number | null = r.balance;
    expect(n).toBeNull();
  });
});

describe("generateId and id healing with a custom id column", () => {
  let n = 0;
  const generateId = () => `gen-${++n}`;

  it("uses generateId on create unless an id is given", async () => {
    const M = db.model("t", { name: "string" }, { driver: new MemoryDriver(), generateId });
    const a = await M.create({ name: "a" });
    const b = await M.create({ id: "mine", name: "b" });
    expect(a.id).toMatch(/^gen-\d+$/);
    expect(b.id).toBe("mine");
  });

  it("heals hand-typed rows: writes only the id and empty timestamps", async () => {
    const driver = new MemoryDriver({
      header: ["app_id", "name", "helper_formula", "updated_at"],
      rows: [
        ["", "typed by hand", "=VLOOKUP()", ""],
        ["k1", "kept", "=VLOOKUP()", "2020-01-01T00:00:00.000Z"],
      ],
    });
    const spy = vi.spyOn(driver, "update");
    const M = db.model(
      "t",
      { name: "string", updated_at: { type: "date", auto: "update" } },
      { driver, idColumn: "app_id", healIds: true, generateId },
    );
    const rows = await M.findMany();
    expect(rows[0]!.id).toMatch(/^gen-\d+$/);
    const values = spy.mock.calls[0]![0][0]!.values;
    expect(values[1]).toBeUndefined();
    expect(values[2]).toBeUndefined();
    expect(driver.rows[0]![0]).toBe(rows[0]!.id);
    expect(driver.rows[0]!.slice(1, 3)).toEqual(["typed by hand", "=VLOOKUP()"]);
    expect(driver.rows[0]![3]).not.toBe("");
    expect(driver.rows[1]).toEqual(["k1", "kept", "=VLOOKUP()", "2020-01-01T00:00:00.000Z"]);
  });
});

describe("sharded models and computed fields", () => {
  it("moving a row to another shard does not copy computed values", async () => {
    const old = new MemoryDriver({ header: ["id", "date", "name", "label"] });
    const next = new MemoryDriver({ header: ["id", "date", "name", "label"] });
    const M = db.sharded(
      "t",
      { date: { type: "date", required: true }, name: "string", label: { type: "string", computed: true } },
      {
        partitionBy: "date",
        shards: [
          { spreadsheetId: "a", years: [2024, 2024], driver: old },
          { spreadsheetId: "b", years: [2025, null], driver: next },
        ],
      },
    );
    const r = await M.create({ date: new Date("2024-06-01T00:00:00Z"), name: "x" });
    old.rows[0]![3] = "computed in sheet a";
    await M.updateById(r.id, { date: new Date("2025-06-01T00:00:00Z") });
    expect(old.rows).toEqual([]);
    expect(next.rows[0]![3]).toBeNull();
  });
});
