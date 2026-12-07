import { describe, expect, it } from "vitest";
import { SheetsApi } from "../src/index.js";

const fake = (calls: { get: number }) =>
  ({
    spreadsheets: {
      get: async () => {
        calls.get++;
        return { data: { sheets: [{ properties: { sheetId: 1, title: "t" }, tables: [] }] } };
      },
      values: { update: async () => ({ data: {} }) },
    },
  }) as any;

describe("metaTtlMs", () => {
  it("fetches the layout every time by default, sharing reads that run at once", async () => {
    const calls = { get: 0 };
    const api = new SheetsApi({ spreadsheetId: "s" }, () => fake(calls));
    await Promise.all([api.listSheets(), api.listSheets()]);
    await api.listSheets();
    expect(calls.get).toBe(2);
  });

  it("reuses the layout within the window, and forgets it after a write", async () => {
    const calls = { get: 0 };
    const api = new SheetsApi({ spreadsheetId: "s", metaTtlMs: 60_000 }, () => fake(calls));
    await api.listSheets();
    await api.listSheets();
    expect(calls.get).toBe(1);
    await api.updateValues("t!A1", [[1]]);
    await api.listSheets();
    expect(calls.get).toBe(2);
  });

  it("hands out copies, so a caller cannot change the shared layout", async () => {
    const api = new SheetsApi({ spreadsheetId: "s", metaTtlMs: 60_000 }, () => fake({ get: 0 }));
    (await api.listSheets())[0]!.title = "changed";
    expect((await api.listSheets())[0]!.title).toBe("t");
  });
});
