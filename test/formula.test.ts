import { describe, expect, it } from "vitest";
import { GSheetDB, TableDriver, type SheetMeta, type SheetsApiLike, type TableMeta } from "../src/index.js";
import { renderFormula, valueRanges } from "../src/drivers/driver.js";
import { MemoryDriver } from "../src/testing.js";
import { colLetter } from "../src/a1.js";

const db = new GSheetDB({ spreadsheetId: "test" });

const schema = {
  category_id: "string",
  amount: "number",
  category_name: { type: "string", formula: '=XLOOKUP({category_id};Category[id];Category[name];"")' },
  label: { type: "string", formula: '={id}&"-"&{amount}' },
} as const;

describe("formula fields", () => {
  it("writes each formula into the rows it adds, with that row's cells", async () => {
    const driver = new MemoryDriver({ header: ["id", "category_id", "amount", "category_name", "label"], rows: [["old", "c0", 1, "", ""]] });
    const Tx = db.model("tx", schema, { driver });
    const [a, b] = await Tx.createMany([
      { category_id: "c1", amount: 5 },
      { category_id: "c2", amount: 7 },
    ]);
    // rows 3 and 4 (row 2 holds "old"); memory rows keep the formula as given to the driver
    expect(driver.rows[1]![3]).toEqual({ formula: '=XLOOKUP({{col:1}};Category[id];Category[name];"")' });
    expect(renderFormula((driver.rows[2]![4] as { formula: string }).formula, 4, (i) => colLetter(i + 1))).toBe('=A4&"-"&C4');
    expect(driver.rows[0]![3]).toBe(""); // other rows untouched
    expect(a!.category_name).toBeNull();
    expect(b!.id).toBeTruthy();
  });

  it("is read only and typed as nullable", async () => {
    const Tx = db.model("tx", schema, { driver: new MemoryDriver() });
    // @ts-expect-error formula fields are not create input
    await expect(Tx.create({ category_id: "c", category_name: "x" })).rejects.toThrow(/computed/);
    const row = await Tx.create({ category_id: "c" });
    const name: string | null = row.category_name;
    expect(name).toBeNull();
  });

  it("creates the formula column like any other", async () => {
    const driver = new MemoryDriver();
    await db.model("tx", schema, { driver }).sync();
    expect(driver.header).toEqual(["id", "category_id", "amount", "category_name", "label"]);
  });

  it("rejects an unknown {column} and a formula without =", async () => {
    const bad = db.model("tx", { a: "string", f: { type: "string", formula: "={nope}*2" } }, { driver: new MemoryDriver() });
    await expect(bad.sync()).rejects.toThrow(/refers to \{nope\}/);
    expect(() => db.model("tx", { f: { type: "string", formula: "A1*2" } }, { driver: new MemoryDriver() })).toThrow(/starts with "="/);
  });

  it("leaves array literals alone", async () => {
    const driver = new MemoryDriver();
    const M = db.model("t", { a: "number", f: { type: "number", formula: "=SUM({1;2})+{a}" } }, { driver });
    await M.create({ a: 1 });
    expect(driver.rows[0]![2]).toEqual({ formula: "=SUM({1;2})+{{col:1}}" });
  });
});

describe("valueRanges", () => {
  it("writes values RAW and formulas USER_ENTERED, one cell each, with the table offset", () => {
    const { raw, formulas } = valueRanges(
      "'T'",
      [{ rowNum: 7, values: ["x", { formula: "={{col:0}}&{{col:2}}" }, 3] }],
      3,
      1,
      colLetter,
    );
    expect(raw).toEqual([
      { range: "'T'!B7:B7", values: [["x"]] },
      { range: "'T'!D7:D7", values: [[3]] },
    ]);
    expect(formulas).toEqual([{ range: "'T'!C7", values: [["=B7&D7"]] }]);
  });
});

describe("TableDriver with formula cells", () => {
  const meta: TableMeta = {
    tableId: "t1",
    name: "items",
    sheetTitle: "Items",
    range: { sheetId: 7, startRowIndex: 0, endRowIndex: 3, startColumnIndex: 0, endColumnIndex: 3 },
    columnProperties: [],
    hasFooter: false,
  };
  const api = () => {
    const calls: { op: string; args: unknown[] }[] = [];
    const a: SheetsApiLike = {
      listSheets: async (): Promise<SheetMeta[]> => [{ sheetId: 7, title: "Items", tables: [meta] }],
      batchUpdate: async (r) => (calls.push({ op: "batchUpdate", args: [r] }), {}),
      getValues: async (range) => (range.endsWith("1:C1") ? [["id", "a", "f"]] : []),
      updateValues: async () => {},
      batchUpdateValues: async (d, input) => void calls.push({ op: "values", args: [d, input ?? "RAW"] }),
      appendValues: async () => {},
    };
    return { a, calls };
  };

  it("appends formula cells empty and writes them in update() as USER_ENTERED", async () => {
    const { a, calls } = api();
    const d = new TableDriver(a, { tableName: "items", tabName: "Items", existing: true });
    await d.init([{ name: "id", type: "string" }], { migrate: false });
    await d.append([["r1", "v", { formula: "={{col:1}}" }]]);
    const cells = ((calls[0]!.args[0] as any[])[0].appendCells.rows[0].values) as unknown[];
    expect(cells[2]).toEqual({});
    await d.update([{ rowNum: 4, values: [undefined, undefined, { formula: "={{col:1}}" }] }]);
    expect(calls.at(-1)!.args).toEqual([[{ range: "'Items'!C4", values: [["=B4"]] }], "USER_ENTERED"]);
  });
});

describe("rows that hold only formula results", () => {
  it("are not data and are never given an id", async () => {
    const driver = new MemoryDriver({
      header: ["id", "category_id", "amount", "category_name", "label"],
      rows: [
        ["", "", "", "", "0002"], // a cleared formula row whose formula still shows something
        ["", "c9", 4, "", ""], // typed by hand: real data, healed
      ],
    });
    const Tx = db.model("tx", schema, { driver });
    const rows = await Tx.findMany();
    expect(rows.map((r) => r.category_id)).toEqual(["c9"]);
    expect(driver.rows[0]![0]).toBe(""); // no id written into the formula row
    expect(driver.rows[1]![0]).toBeTruthy();
  });
});
