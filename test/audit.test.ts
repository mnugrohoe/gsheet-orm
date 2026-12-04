import { describe, expect, it } from "vitest";
import { GSheetDB, type SheetMeta, type SheetsApiLike } from "../src/index.js";
import { SheetDriver } from "../src/drivers/sheet.js";
import { MemoryDriver } from "../src/testing.js";

// Regression tests for the 2026-12 debug audit. Errors are matched by message (see AGENTS.md:
// `instanceof GSheetError` is flaky across vitest workers on Windows).

const db = new GSheetDB({ spreadsheetId: "test" });

describe("create never duplicates an id", () => {
  const make = () =>
    db.model("items", { name: "string" }, { driver: new MemoryDriver({ kind: "table" }) });

  it("rejects an id that already exists", async () => {
    const Item = make();
    await Item.create({ id: "a", name: "first" });
    await expect(Item.create({ id: "a", name: "second" })).rejects.toThrow(/"id" must be unique/);
    expect(await Item.count()).toBe(1);
  });

  it("rejects the same id twice in one createMany", async () => {
    const Item = make();
    await expect(
      Item.createMany([
        { id: "b", name: "one" },
        { id: "b", name: "two" },
      ]),
    ).rejects.toThrow(/"id" must be unique/);
    expect(await Item.count()).toBe(0);
  });

  it("still lets update keep its own unique value", async () => {
    const Item = db.model(
      "u",
      { email: { type: "string", unique: true }, n: "number" },
      { driver: new MemoryDriver() },
    );
    const row = await Item.create({ email: "x@y", n: 1 });
    await expect(Item.updateById(row.id, { email: "x@y", n: 2 })).resolves.toMatchObject({ n: 2 });
  });
});

class TabApi implements SheetsApiLike {
  written: { range: string; values: unknown[][] }[] = [];
  constructor(
    private header: unknown[],
    private rows: unknown[][] = [],
  ) {}
  async listSheets(): Promise<SheetMeta[]> {
    return [{ sheetId: 1, title: "items", tables: [], rowCount: 1000, columnCount: 26 }];
  }
  async batchUpdate() {
    return {};
  }
  async getValues(range: string) {
    return range.endsWith("!1:1") ? [this.header] : this.rows;
  }
  async updateValues(range: string, values: unknown[][]) {
    this.written.push({ range, values });
  }
  async batchUpdateValues(data: { range: string; values: unknown[][] }[]) {
    this.written.push(...data);
  }
  async appendValues() {}
}

describe("plain tab with a blank header cell", () => {
  it("keeps every column at its real position", async () => {
    const api = new TabApi(["id", "", "name"], [["r1", "note typed by hand", "Alice"]]);
    const d = new SheetDriver(api, { tabName: "items", existing: true, create: true });
    const header = await d.init(
      [
        { name: "id", type: "string" },
        { name: "name", type: "string" },
        { name: "age", type: "number" },
      ],
      { migrate: true },
    );
    expect(header).toEqual(["id", "", "name", "age"]);
    // the new column goes after the last used one, not over the blank one
    expect(api.written[0]).toEqual({ range: "'items'!A1", values: [["id", "", "name", "age"]] });
  });

  it("reads and writes the right cells through a model", async () => {
    const api = new TabApi(["id", "", "name"], [["r1", "note typed by hand", "Alice"]]);
    const Person = new GSheetDB({ spreadsheetId: "s" }).model(
      "items",
      { name: "string" },
      { source: "sheet", migrate: false, driver: undefined },
    );
    // reach the fake api through the model's api getter
    (Person as unknown as { getApi: () => SheetsApiLike }).getApi = () => api;
    expect((await Person.findMany()).map((p) => p.name)).toEqual(["Alice"]);
    await Person.updateById("r1", { name: "Bob" });
    expect(api.written.at(-1)).toEqual({ range: "'items'!C2:C2", values: [["Bob"]] });
  });
});

describe("sharded model partitioned by an auto or default field", () => {
  it("routes a create without the field to the shard of now", async () => {
    const thisYear = new Date().getUTCFullYear();
    const old = new MemoryDriver();
    const current = new MemoryDriver();
    const Log = db.sharded(
      "log",
      { msg: "string", createdAt: { type: "date", auto: "create" } },
      {
        partitionBy: "createdAt",
        shards: [
          { spreadsheetId: "old", years: [2000, thisYear - 1], driver: old },
          { spreadsheetId: "now", years: [thisYear, null], driver: current },
        ],
      },
    );
    const row = await Log.create({ msg: "hi" });
    expect(row.createdAt).toBeInstanceOf(Date);
    expect(current.rows).toHaveLength(1);
    expect(old.rows).toHaveLength(0);
  });

  it("uses the field default to pick the shard", async () => {
    const a = new MemoryDriver();
    const b = new MemoryDriver();
    const M = db.sharded(
      "m",
      { seq: { type: "number", default: 150 }, msg: "string" },
      {
        partitionBy: "seq",
        shards: [
          { spreadsheetId: "a", to: 100, driver: a },
          { spreadsheetId: "b", from: 100, driver: b },
        ],
      },
    );
    await M.create({ msg: "x" });
    expect(b.rows).toHaveLength(1);
  });
});

import { retryDelay } from "../src/client.js";

describe("retry delays (audit 2026-12)", () => {
  it("waits for Retry-After on 429", () => {
    expect(retryDelay(429, { response: { headers: { "retry-after": "12" } } }, 0, 500)).toBe(12_000);
  });
  it("backs off long enough for a per-minute quota on 429", () => {
    const total = [0, 1, 2, 3].reduce((s, a) => s + retryDelay(429, {}, a, 500), 0);
    expect(total).toBeGreaterThan(45_000); // 65 s with jitter 0.75..1.25: at least 48.75 s
    expect(retryDelay(429, {}, 9, 500)).toBeLessThanOrEqual(30_000 * 1.25);
  });
  it("keeps short delays for other errors", () => {
    expect(retryDelay(503, {}, 0, 500)).toBeLessThanOrEqual(625);
  });
});
