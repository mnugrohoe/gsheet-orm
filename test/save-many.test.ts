import { describe, expect, it, vi } from "vitest";
import { GSheetDB } from "../src/index.js";
import { MemoryDriver } from "../src/testing.js";

const schema = {
  sku: { type: "string", required: true, unique: true },
  name: { type: "string", required: true },
  stock: { type: "number", default: 0 },
  updatedAt: { type: "date", auto: "update" },
} as const;

describe("Model.saveMany", () => {
  const make = () => {
    const driver = new MemoryDriver({ kind: "table" });
    const Item = new GSheetDB().model("items", schema, { driver });
    return { driver, Item };
  };

  it("updates the ids it finds and adds the rest, after one read", async () => {
    const { driver, Item } = make();
    await Item.importMany([
      { id: "a", sku: "A", name: "Old A", stock: 1 },
      { id: "b", sku: "B", name: "Old B", stock: 2 },
    ]);
    const read = vi.spyOn(driver, "read");
    const saved = await Item.saveMany([
      { id: "b", name: "New B" },
      { id: "c", sku: "C", name: "New C" },
    ]);
    expect(saved.map((r) => [r.id, r.name])).toEqual([["b", "New B"], ["c", "New C"]]);
    // one read to sort updates from inserts, one more for the insert's unique check
    expect(read).toHaveBeenCalledTimes(2);
    const rows = await Item.findMany({ orderBy: { field: "sku" } });
    expect(rows.map((r) => [r.id, r.name, r.stock])).toEqual([
      ["a", "Old A", 1],
      ["b", "New B", 2],
      ["c", "New C", 0],
    ]);
  });

  it("keeps a given auto date, and stamps one that is not given", async () => {
    const { Item } = make();
    await Item.importMany([{ id: "a", sku: "A", name: "A" }]);
    const kept = new Date("2026-01-02T03:04:05.000Z");
    await Item.saveMany([{ id: "a", name: "A2", updatedAt: kept }]);
    expect((await Item.findById("a"))!.updatedAt).toEqual(kept);
    await Item.saveMany([{ id: "a", name: "A3" }]);
    expect((await Item.findById("a"))!.updatedAt!.getTime()).toBeGreaterThan(kept.getTime());
  });

  it("refuses a missing or repeated id, a new row without its required fields, and a taken unique value", async () => {
    const { Item } = make();
    await Item.importMany([{ id: "a", sku: "A", name: "A" }]);
    await expect(Item.saveMany([{ name: "x" } as never])).rejects.toThrow(/id is required/);
    await expect(Item.saveMany([{ id: "a", name: "x" }, { id: "a", name: "y" }])).rejects.toThrow(/twice/);
    await expect(Item.saveMany([{ id: "n", name: "no sku" }])).rejects.toThrow(/sku/);
    await expect(Item.saveMany([{ id: "n", sku: "A", name: "dup" }])).rejects.toThrow(/unique/);
  });
});

describe("ShardedModel.saveMany", () => {
  const make = () => {
    const drivers = { y2024: new MemoryDriver(), y2025: new MemoryDriver() };
    const db = new GSheetDB({
      shards: [
        { spreadsheetId: "ss-2024", years: [2024, 2024], driver: drivers.y2024 },
        { spreadsheetId: "ss-2025", years: [2025, null], driver: drivers.y2025 },
      ],
    });
    const Orders = db.model("orders", { no: "string", date: { type: "date", required: true } }, { partitionBy: "date" });
    return { drivers, Orders };
  };

  it("routes rows by year and moves a row whose year changed", async () => {
    const { drivers, Orders } = make();
    await Orders.importMany([{ id: "o1", no: "1", date: new Date("2024-06-01") }]);
    await Orders.saveMany(
      [
        { id: "o1", no: "1", date: new Date("2025-02-01") },
        { id: "o2", no: "2", date: new Date("2024-03-01") },
      ],
      { previous: { o1: new Date("2024-06-01"), o2: null } },
    );
    const by = async (d: MemoryDriver) => (await d.read()).map((r) => r.values.join("|"));
    expect((await by(drivers.y2024)).some((v) => v.includes("o1"))).toBe(false);
    expect((await Orders.findById("o1"))!.date).toEqual(new Date("2025-02-01"));
    expect((await Orders.findById("o2"))!.date).toEqual(new Date("2024-03-01"));
  });

  it("a new row named with null in previous never reads the other spreadsheets", async () => {
    const { drivers, Orders } = make();
    const read = vi.spyOn(drivers.y2024, "read");
    await Orders.saveMany([{ id: "n", no: "n", date: new Date("2025-05-05") }], { previous: { n: null } });
    expect(read).not.toHaveBeenCalled();
  });

  it("needs the partition field on every row", async () => {
    const { Orders } = make();
    await expect(Orders.saveMany([{ id: "x", no: "x" }])).rejects.toThrow(/route/);
  });
});
