import { describe, expect, it } from "vitest";
import { SheetsApi, type RequestEvent } from "../src/index.js";

const quota = () => Object.assign(new Error("Quota exceeded"), { response: { status: 429, headers: {} } });

describe("onRequest", () => {
  it("reports every request, retries included, with its kind and status", async () => {
    const events: RequestEvent[] = [];
    let n = 0;
    const api = new SheetsApi(
      { spreadsheetId: "s", retry: { retries: 2, baseDelayMs: 1 }, onRequest: (e) => events.push(e) },
      () =>
        ({
          spreadsheets: {
            values: {
              get: async () => {
                if (n++ === 0) throw quota();
                return { data: { values: [[1]] } };
              },
              update: async () => ({ data: {} }),
            },
          },
        }) as any,
    );
    expect(await api.getValues("a!A1")).toEqual([[1]]);
    await api.updateValues("a!A1", [[2]]);
    expect(events.map(({ method, kind, attempt, status }) => ({ method, kind, attempt, status }))).toEqual([
      { method: "getValues", kind: "read", attempt: 0, status: 429 },
      { method: "getValues", kind: "read", attempt: 1, status: 200 },
      { method: "updateValues", kind: "write", attempt: 0, status: 200 },
    ]);
    expect(events.every((e) => e.spreadsheetId === "s" && e.ms >= 0)).toBe(true);
  });

  it("never lets a failing callback break the request", async () => {
    const api = new SheetsApi(
      {
        spreadsheetId: "s",
        onRequest: () => {
          throw new Error("counter broke");
        },
      },
      () => ({ spreadsheets: { values: { get: async () => ({ data: { values: [] } }) } } }) as any,
    );
    expect(await api.getValues("a!A1")).toEqual([]);
  });
});
