---
name: gsheet-orm
description: Use @mnugrohoe/gsheet-orm to read and write Google Sheets as typed models. Covers GSheetDB setup, schemas and field options, computed and formula columns, row ids and healing, partial updates, model options for existing spreadsheets, caching, errors, sharding, joins and tests with MemoryDriver. Load before adding or changing a model, a query or a write against Google Sheets.
license: MIT
metadata:
  author: mnugrohoe
  source: https://github.com/mnugrohoe/gsheet-orm
---

# gsheet-orm

Typed ORM for Google Sheets. A model maps to a Sheets Table (preferred) or a plain tab. The full reference is `docs/API.md` in the package; this skill is the short version plus the mistakes to avoid.

## Setup

```ts
import { GSheetDB } from "@mnugrohoe/gsheet-orm";

const db = new GSheetDB({
  spreadsheetId: process.env.SHEET_ID,
  credentials: { clientEmail: process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL!, privateKey: process.env.GOOGLE_PRIVATE_KEY! },
});
```

- With no options it reads `GOOGLE_SERVICE_ACCOUNT_EMAIL` and `GOOGLE_PRIVATE_KEY`. A literal `\n` in the key is turned into a newline.
- Server code only. The service account key never reaches the browser.
- Share the spreadsheet with the service account email, or every call fails with `API`.
- `onRequest(event)` on the client sees every Google request, retries included: `{ spreadsheetId, method, kind: "read" | "write", attempt, status, ms }`. Use it to count reads against the 60-a-minute quota or log 429s; it cannot break a request.
- `metaTtlMs` (default 0) reuses a spreadsheet's layout (`listSheets`, needed before every Table read) for that long; any write through the client clears it. Set a few seconds for jobs that read many Tables; a hand edit adding rows may be missed for that window.
- One request waits at most `timeoutMs` (default 60000, `false` for no limit). A timeout throws `API` and is not retried: a write may still have landed, so read before writing again.

## Schema

```ts
const Transaction = db.model("transaction", {
  date: { type: "date", required: true },
  amount: { type: "number", required: true },
  kind: { type: "string", enum: ["income", "expense"] as const },
  account_name: { type: "string", computed: true },   // formula column in the sheet
  updated_at: { type: "date", auto: "update" },
});
```

- Types: `string`, `number`, `boolean`, `date`, `json`. Empty cells read as `null`.
- Options: `required`, `unique`, `default` (value or function), `enum` (string, use `as const`), `auto` (`"create"` or `"update"`, date only), `computed`.
- `computed: true` for anything the sheet fills (formula, lookup). It is read only, typed `T | null`, never written, never added by `migrate`, and cannot be combined with `required`, `unique`, `default` or `auto`. Passing it to `create` or `update` throws `VALIDATION`.
- `formula: '=XLOOKUP({category_id};category[id];category[name];"")'` makes the library write that formula into every row it adds (`{column}` = that column's cell in the same row, `{id}` = the id column). Same rules as `computed`, but the column is created like any other. Costs one extra read and write per create. Start it with `=IF({id}="";"";…)` so a row without an id shows blanks.
- `dropdownFrom: { table: "category", column: "name" }` (string fields, Table mode) makes the column a dropdown of another Table's column, so people pick a name. Pair it with a `formula` column that looks the id up from the name. Set when the model connects with `migrate` on; the value is not checked on write.
- `id` is reserved. Every row has `id: string`.

## Model options for a spreadsheet you already have

Set these when the sheet is maintained by people, so the app never changes its structure:

```ts
db.model("transaction", schema, {
  source: "table",        // Tables only; a tab with data but no Table throws SCHEMA
  create: false,          // a missing tab or table throws SCHEMA instead of being created
  migrate: false,         // a missing column throws SCHEMA instead of being added
  idColumn: "app_id",     // an existing id column; do not also declare it as a field
  healIds: true,          // with a custom idColumn healing is off unless set
  generateId: v7,         // e.g. UUID v7 from "uuid", sortable by creation time
  idPosition: "last",     // id column at the end of new tables and after arrange()
  cache: { ttlMs: 5_000 },
});
```

`await model.arrange()` moves the columns into schema order (fields as declared, unknown columns, then the id when `idPosition: "last"`); `check().ordered` says whether it is needed. `await db.readMany([A, B, C], { maxAgeMs })` fetches the rows of many models in one `batchGet` per spreadsheet and hands each to its next read (once; any write forgets them), so a page that reads many models costs one read request. `db.copySheets({ from, sheets, replace, sheetMap, pivot, chart })` copies report tabs from another spreadsheet and rewrites their formulas, charts and pivot tables for the new tables.

An app with many models should wrap `db.model` once with its defaults (a `defineModel(name, schema)` helper that returns a lazy getter), so every model gets the same options and the client is only built on first use.

## Reading and writing

```ts
await Transaction.findMany({ where: { kind: "expense", amount: { gte: 100_000 } }, orderBy: { field: "date", dir: "desc" }, limit: 50 });
await Transaction.findById(id);
await Transaction.create({ date: new Date(), amount: 25_000, kind: "expense" });
await Transaction.updateById(id, { amount: 30_000 });
await Transaction.deleteById(id);
await Transaction.saveMany([{ id, amount: 30_000 }, { id: newId, date, amount: 5_000, kind: "expense" }]); // by id: update or add, one read
```

- Updates are partial: only the cells you pass (plus `auto: "update"` dates) are written. Formulas, computed columns, columns outside the schema and hand edits to other fields survive.
- Id healing writes only the id cell and empty `auto` dates of rows typed in by hand.
- Values are written raw: `"=1+1"` is stored as text, never run.
- Every update or delete reads first, so it costs at least two API calls. To write many rows with different values, use `saveMany` (one read for the batch; given `auto` dates are kept), not `updateById` in a loop. Mind the quota (about 60 reads per minute per user); use `cache` for read-heavy pages and `{ fresh: true }` when a read must skip it.
- A Table is never emptied by `delete`: the last row is cleared and keeps its formulas. A 429 quota error is retried for about a minute.
- No transactions or locks. Two writers can race; `unique` is checked against the last read only.
- A Sheets Table copies formulas only into rows added empty, so a `computed` column of an app row stays `null`. To get formulas in app rows, define them with `formula`.

## Errors

Every error is a `GSheetError` with `code`: `CONFIG`, `SCHEMA`, `VALIDATION`, `UNIQUE`, `SHARD`, `API` (`cause` holds Google's error). Map them to user messages at the boundary; never show raw Google errors.

## Sharding and joins

- Give `GSheetDB` a `shards` list (spreadsheet per year or id range) and a model `partitionBy: "date"`, and its rows are split across spreadsheets. `partitionBy` cannot be a computed field. When `create` leaves it out, its `auto` or `default` value picks the spreadsheet. `findPage`, `pages` and `findLatest` read newest first without loading every shard.
- `Orders.join(Customer, { on: ["customerId", "id"], as: "customer" })` joins in memory, across spreadsheets too.

## Tests

```ts
import { MemoryDriver } from "@mnugrohoe/gsheet-orm/testing";
const Item = new GSheetDB().model("items", schema, { driver: new MemoryDriver({ kind: "table" }) });
```

Use `MemoryDriver` so tests never touch Google. `header` and `rows` seed hand-made data. On Windows, `toThrow(GSheetError)` can fail across vitest workers now and then; match the message or `code` instead.

## Common mistakes

- Declaring the `idColumn` header as a field too.
- Leaving `create` and `migrate` on for a sheet people edit: the library may add tabs or columns. Run `await model.check()` first: it reports missing and extra columns (per shard on a sharded model) and writes nothing.
- Writing a formula column instead of marking it `computed` or giving it a `formula`.
- Writing `formula` with the wrong argument separator: use the spreadsheet locale's (`;` or `,`), else the cell shows `#ERROR!`.
- Calling it from client components or exposing the service account key.
- Expecting a hand edit in Sheets to show up before the cache TTL ends.
