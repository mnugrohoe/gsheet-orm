import { describe, expect, it } from "vitest";
import { DEFAULT_TIMEOUT_MS, SheetsApi, isTimeout, lazySheets } from "../src/client.js";

const fakeApi = (fail: () => never, calls: { n: number }) =>
  ({
    spreadsheets: {
      values: {
        get: async () => {
          calls.n++;
          fail();
        },
      },
    },
  }) as any;

describe("request timeout", () => {
  it("throws once, without a retry, when a request runs out of time", async () => {
    const calls = { n: 0 };
    const timeout = Object.assign(new Error("The operation was aborted due to timeout"), { name: "TimeoutError" });
    const api = new SheetsApi({ spreadsheetId: "s", retry: { retries: 3, baseDelayMs: 1 } }, () =>
      fakeApi(() => {
        throw timeout;
      }, calls),
    );
    await expect(api.getValues("a!A1")).rejects.toThrow(/did not answer in time/);
    expect(calls.n).toBe(1);
  });

  it("still retries a dropped connection", async () => {
    const calls = { n: 0 };
    const reset = Object.assign(new Error("socket hang up"), { code: "ETIMEDOUT" });
    const api = new SheetsApi({ spreadsheetId: "s", retry: { retries: 2, baseDelayMs: 1 } }, () =>
      fakeApi(() => {
        throw reset;
      }, calls),
    );
    await expect(api.getValues("a!A1")).rejects.toThrow(/Google Sheets API error/);
    expect(calls.n).toBe(3);
  });

  it("tells a timeout from other errors", () => {
    expect(isTimeout({ name: "AbortError" })).toBe(true);
    expect(isTimeout({ message: "timeout of 60000ms exceeded" })).toBe(true);
    expect(isTimeout({ code: "ETIMEDOUT", message: "connect ETIMEDOUT" })).toBe(false);
    expect(isTimeout({ message: "Requested entity was not found." })).toBe(false);
  });

  it("passes the timeout to the Google client, 60 s by default", () => {
    const credentials = { clientEmail: "a@b.iam.gserviceaccount.com", privateKey: "key" };
    const optionsOf = (api: any) => api.context._options;
    expect(optionsOf(lazySheets({ credentials })()).timeout).toBe(DEFAULT_TIMEOUT_MS);
    expect(optionsOf(lazySheets({ credentials, timeoutMs: 5000 })()).timeout).toBe(5000);
    expect(optionsOf(lazySheets({ credentials, timeoutMs: false })()).timeout).toBeUndefined();
  });
});
