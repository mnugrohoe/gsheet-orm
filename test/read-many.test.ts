import { describe, expect, it } from "vitest";
import { GSheetDB, Model } from "../src/index.js";
import { MemoryDriver } from "../src/testing.js";
import type { RawRow } from "../src/drivers/driver.js";

// A driver that can plan its read: the range it would fetch, and how to turn the fetched values into rows.
class Planned extends MemoryDriver {
  reads = 0;
  constructor(private readonly range: string | null, header: string[], rows: unknown[][]) {
    super({ header, rows });
  }
  async readPlan() {
    return { range: this.range, rows: (values: unknown[][]): RawRow[] => values.map((v, i) => ({ rowNum: i + 2, values: v })) };
  }
  override async read() {
    this.reads++;
    return super.read();
  }
}

const fakeApi = (data: Record<string, unknown[][]>, calls: { batch: string[][]; get: string[] }) =>
  ({
    batchGetValues: async (ranges: string[]) => {
      calls.batch.push(ranges);
      return ranges.map((r) => data[r] ?? []);
    },
    getValues: async (range: string) => {
      calls.get.push(range);
      return data[range] ?? [];
    },
  }) as any;

const setup = () => {
  const calls = { batch: [] as string[][], get: [] as string[] };
  const api = fakeApi({ "a!A2:B": [["1", "x"]], "b!A2:B": [["2", "y"], ["3", "z"]] }, calls);
  const a = new Planned("a!A2:B", ["id", "name"], []);
  const b = new Planned("b!A2:B", ["id", "name"], []);
  const empty = new Planned(null, ["id", "name"], []);
  const A = new Model("a", { name: "string" }, { driver: a }, () => api);
  const B = new Model("b", { name: "string" }, { driver: b }, () => api);
  const E = new Model("e", { name: "string" }, { driver: empty }, () => api);
  return { calls, a, b, A, B, E, db: new GSheetDB({ spreadsheetId: "s" }) };
};

describe("db.readMany", () => {
  it("fetches the ranges of many models in one request", async () => {
    const { calls, A, B, db } = setup();
    await db.readMany([A, B]);
    expect(calls.batch).toEqual([["a!A2:B", "b!A2:B"]]);
    expect(calls.get).toEqual([]);
  });

  it("gives each model its rows on its next read without a request of its own", async () => {
    const { a, b, A, B, db } = setup();
    await db.readMany([A, B]);
    expect((await A.findMany()).map((r) => r.name)).toEqual(["x"]);
    expect((await B.findMany()).map((r) => r.name)).toEqual(["y", "z"]);
    expect(a.reads + b.reads).toBe(0);
  });

  it("takes the rows once: the read after that goes to the driver again", async () => {
    const { a, A, db } = setup();
    await db.readMany([A]);
    await A.findMany();
    await A.findMany();
    expect(a.reads).toBe(1);
  });

  it("drops the rows after a write, and when they are older than maxAgeMs", async () => {
    const { a, A, db } = setup();
    await db.readMany([A]);
    await A.create({ name: "new" });
    const before = a.reads;
    expect((await A.findMany()).map((r) => r.name)).toEqual(["new"]);
    expect(a.reads).toBeGreaterThan(before);
    await db.readMany([A], { maxAgeMs: -1 });
    const again = a.reads;
    await A.findMany();
    expect(a.reads).toBeGreaterThan(again);
  });

  it("needs no request for a Table with no body rows", async () => {
    const { calls, E, db } = setup();
    await db.readMany([E]);
    expect(calls.batch).toEqual([]);
    expect(await E.findMany()).toEqual([]);
  });

  it("leaves a model whose driver cannot plan a read to read for itself", async () => {
    const calls = { batch: [] as string[][], get: [] as string[] };
    const plain = new Model("p", { name: "string" }, { driver: new MemoryDriver({ header: ["id", "name"], rows: [["1", "q"]] }) }, () => fakeApi({}, calls));
    await new GSheetDB({ spreadsheetId: "s" }).readMany([plain]);
    expect(calls.batch).toEqual([]);
    expect((await plain.findMany()).map((r) => r.name)).toEqual(["q"]);
  });
});
