# API reference

Complete reference for `@mnugrohoe/gsheet-orm`. For a short introduction see the [README](../README.md).

- [Import](#import)
- [GSheetDB](#gsheetdb)
- [Schema](#schema)
- [Model options](#model-options)
- [Reading data](#reading-data) · [where](#where) · [orderBy, limit, offset](#orderby-limit-offset)
- [Writing data](#writing-data)
- [Sharding](#sharding-one-model-over-many-spreadsheets)
- [Joins](#joins)
- [Caching](#caching)
- [Errors](#errors)
- [Testing](#testing)
- [Advanced](#advanced)
- [Recipes](#recipes)

All examples use this model unless stated otherwise:

```ts
import { GSheetDB } from "@mnugrohoe/gsheet-orm";

const db = new GSheetDB({ spreadsheetId: process.env.SHEET_ID! });

const Item = db.model("items", {
  sku: { type: "string", required: true, unique: true },
  name: { type: "string", required: true },
  stock: { type: "number", default: 0 },
  status: { type: "string", enum: ["active", "retired"], default: "active" },
  meta: "json",
  seenAt: "date",
});
```

## Import

```ts
import {
  GSheetDB,        // entry point
  GSheetError,     // error class
  join,            // standalone join
  type InferRow,   // row type of a model
} from "@mnugrohoe/gsheet-orm";

import { MemoryDriver } from "@mnugrohoe/gsheet-orm/testing"; // for unit tests
```

Both ESM and CommonJS are supported. Node 18 or newer. Server-side only.

---

## GSheetDB

The entry point. It holds the Google login and creates models.

### `new GSheetDB(options?)`

| Option          | Type                                          | Default                                      | Description                                                                                  |
| --------------- | --------------------------------------------- | -------------------------------------------- | -------------------------------------------------------------------------------------------- |
| `spreadsheetId` | `string`                                      | none                                         | Default spreadsheet. Optional if every model sets its own `spreadsheetId` or uses shards.    |
| `credentials`   | `{ clientEmail: string; privateKey: string }` | env `GOOGLE_SERVICE_ACCOUNT_EMAIL` / `GOOGLE_PRIVATE_KEY` | Service account. A literal `\n` in the private key is converted to a newline.                |
| `auth`          | auth client                                   | none                                         | Your own `GoogleAuth`, `JWT` or `OAuth2Client`. Takes precedence over `credentials`.         |
| `timeoutMs` | `number` or `false` | `60000` | How long one Sheets API request may take. A request that runs out of time is not retried, since a write may still have landed, and throws `API`. `false` waits as long as Google takes. |
| `retry`         | `{ retries?: number; baseDelayMs?: number }` or `false` | `{ retries: 4, baseDelayMs: 500 }` | Retries on HTTP 408, 429, 500, 502, 503, 504 and network resets, with exponential backoff. A 429 (quota, counted per minute) waits for `Retry-After`, else 10 x `baseDelayMs` doubled each time, at most 30 s: 5, 10, 20 and 30 s by default. |
| `onRequest` | `(event: RequestEvent) => void` | none | Called after every HTTP request to the Sheets API, each retry too, since each counts against Google's per-minute quota. `event`: `spreadsheetId`, `method` (`"getValues"`, `"batchUpdate"`, ...), `kind` (`"read"` or `"write"`, the two quotas), `attempt` (0 first, then each retry), `status` (200, 429, ...; `undefined` for a network error or a timeout) and `ms`. An error thrown in it is ignored. |
| `metaTtlMs` | `number` | `0` | Reuse a spreadsheet's layout (tabs and Tables, one read) for this long. Every read of a Table needs it, so a job reading many Tables of one spreadsheet spends most of its read quota there. Any write through the client forgets it at once; a hand edit that adds or moves rows can be missed for up to this long. With `0`, reads running at the same time still share one request. |
| `shards`        | `ShardDef[]`                                  | none                                         | Spreadsheets the database is split over, by range. Models opt in with `partitionBy`. See [Sharding](#sharding-one-model-over-many-spreadsheets). |
| `concurrency`   | `number`                                      | `4`                                          | Max spreadsheets a sharded model reads at the same time.                                     |

Credentials are only read on the first Google call, so constructing a `GSheetDB` never throws. A missing credential throws `GSheetError` with code `CONFIG` on first use.

```ts
// from environment variables
const db = new GSheetDB({ spreadsheetId: process.env.SHEET_ID! });

// explicit credentials
const db2 = new GSheetDB({
  spreadsheetId: "1AbC...",
  credentials: {
    clientEmail: "bot@my-project.iam.gserviceaccount.com",
    privateKey: process.env.MY_KEY!,
  },
});

// several spreadsheets, no default
const db3 = new GSheetDB();
```

### `db.model(name, schema, options?)`

Defines a model. `name` is also the default table and tab name. See [Schema](#schema) and [Model options](#model-options).

It is the same function for normal and sharded models, and the two have the same methods:

- **Without `partitionBy`:** the model lives in one spreadsheet, the default `spreadsheetId` or the one in its options. Returns a `Model`.
- **With `partitionBy`:** rows are split over the `shards` declared on `GSheetDB`, routed by that field. Returns a `ShardedModel`. See [Sharding](#sharding-one-model-over-many-spreadsheets).

```ts
const Customer = db.model("customers", { name: "string", tier: "string" });

// on another spreadsheet
const Archive = db.model("items", { sku: "string" }, { spreadsheetId: "1Other..." });

// split by year over the shards of the GSheetDB
const Orders = db.model("orders", { date: { type: "date", required: true } }, { partitionBy: "date" });
```

### `db.sharded(name, schema, options)`

Same as `db.model(name, schema, { partitionBy, shards })`, always using the `shards` you pass. Use it, or pass `shards` in the model options, when one model needs its own shard list. See [Sharding](#sharding-one-model-over-many-spreadsheets).

### `db.readMany(models, options?)`

Reads many models ahead in as few requests as possible. The ranges of the models that live in one spreadsheet go out in one `values.batchGet`, and each model keeps its rows for its next read. A page that needs ten models then spends one read request on their rows instead of ten (the layout read is shared as before; set `metaTtlMs` to reuse it).

```ts
await db.readMany([Account, Category, Budget, Debt]);
const accounts = await Account.findMany(); // the rows are already here, no request
```

- `maxAgeMs` (default 5000): how long a model keeps its rows. They are used once, by the next read, and forgotten by any write through that model, so a read never sees older data than `maxAgeMs`. Reads that ask for `fresh` take them too.
- A model with a fresh `cache`, a sharded model (its rows sit in several spreadsheets) and a driver that cannot plan a read (`Driver.readPlan` is optional) read for themselves, as before.
- It fetches only. Nothing is written and no result is returned; errors from Google throw as for any read.

### `db.copySheets(options)`

Copies tabs from another spreadsheet into this one (or into `to`), with their formats, charts and pivot tables. Use it to bring a report or dashboard tab over to a new spreadsheet. Google's copy turns every reference to a tab or Table that is not part of the copy into `#REF!`, so `copySheets` writes each formula again from the source text, after your `replace` list, and rebuilds the charts and pivot tables that read other tabs.

```ts
const result = await db.copySheets({
  from: OLD_SPREADSHEET_ID,
  sheets: ["Account Summary", { sheet: "Dashboard Monthly", title: "Dashboard" }], // copied together
  replace: [
    ["Account[Amount IDR]", "account[balance_idr]"], // a string replaces every occurrence
    [/Transaction\[Date\]/g, "transaction[date]"],   // a RegExp follows its flags
  ],
  sheetMap: { Transaction: "transaction" }, // tabs not copied, read by charts and pivot tables
  pivot: (pivotTable, at) => pivotTable,    // optional: rewrite a pivot table (return null to leave it out)
  chart: (chart, at) => chart,              // optional: rewrite a rebuilt chart (return null to keep Google's copy)
  overwrite: true,                          // replace tabs of the same title (default: SCHEMA error)
});
// { sheets: [{ title, sheetId }], formulas: 164, skippedCharts: [{ sheet, reason }] }
```

- Tabs in one call are copied together: formulas, charts and pivot tables that point from one to another keep working, also when you rename them with `title`. A Table on a copied tab keeps its name; when the tab it replaces held a Table of the same name, Google would call the copy `<name>_2`, so `copySheets` names it back.
- Formulas are written as typed, in the source spreadsheet's locale (`;` or `,` between arguments). Copy between spreadsheets with the same locale.
- A chart that reads only its own tab is kept as Google copied it. A chart that reads another tab is rebuilt with the sheet ids mapped (copied tabs and `sheetMap`). One Google cannot describe through the API, or that reads a tab you did not map, is listed in `skippedCharts`.
- Pivot tables get the same sheet id mapping; `pivot` can change the rest, for example the column offsets when the source table has other columns.
- `chart` gets each chart that is rebuilt, as `{ spec, position }` with sheet ids mapped, and `at.title(sheetId)` to tell which destination tab a range is on. Use it to point a series at other columns. `lineSmoothing`, which Google returns on every basic chart but refuses on area, column and bar charts, is dropped before the chart is added.

### `db.apiFor(spreadsheetId)` and `db.api`

Low-level handle for one spreadsheet (see [Advanced](#advanced)). All spreadsheets share one Google login. `db.api` is the handle for the default spreadsheet and throws `CONFIG` if there is none.

---

## Schema

A schema is an object of field name to field definition. Each field is either a type name or an object.

```ts
const schema = {
  name: "string",                                   // shorthand
  sku: { type: "string", required: true, unique: true },
  stock: { type: "number", default: 0 },
  status: { type: "string", enum: ["active", "retired"] as const, default: "active" },
  createdBy: { type: "string", default: () => "system" },
};
```

### Field types

| Type        | TypeScript value | Stored in a plain tab | Table column type |
| ----------- | ---------------- | --------------------- | ----------------- |
| `"string"`  | `string`         | text                  | `TEXT` (or `DROPDOWN` with `enum`) |
| `"number"`  | `number`         | number                | `DOUBLE`          |
| `"boolean"` | `boolean`        | `TRUE` / `FALSE`      | `BOOLEAN`         |
| `"date"`    | `Date`           | ISO string (UTC)      | no column type, a `DATE_TIME` cell format (real date, UTC). A `DATE` or `DATE_TIME` column type always shows US month/day order, so it is not used |
| `"json"`    | `unknown`        | JSON text             | `TEXT`            |

Empty cells read as `null`. Table column types are only set when the library creates the table. Existing tables are not changed.

A new Table has one empty body row (Google cannot add rows to a Table without one). The first row inserted fills it, and only the cells that get a value are written, so a formula row that still shows blank keeps its formulas.

### Field options

| Option     | Applies to  | Description                                                                                          |
| ---------- | ----------- | ---------------------------------------------------------------------------------------------------- |
| `required` | all         | Rejects `null`, `undefined` and `""`. Required fields are non-null in the row type and mandatory in `create`. |
| `unique`   | all         | No two rows may have the same value. Checked on `create`, `createMany`, `update`, `importMany`. `null` is ignored. |
| `default`  | all         | A value, or a function called once per row. Used on create when the field is `undefined`.             |
| `enum`     | `"string"`  | Allowed values. Validated on write. Becomes a dropdown column in a new table. Use `as const` for literal types. |
| `dropdownFrom` | `"string"` | `{ table, column }`: the column becomes a dropdown of another Table's column. Table mode only. See [dropdowns from another table](#dropdowns-from-another-table). |
| `auto`     | `"date"`    | `"create"`: set to now when the row is created. `"update"`: set to now on create and on every update. See [timestamps](#row-id-and-timestamps). |
| `computed` | all         | Read-only column filled by the sheet (a formula or lookup). See [computed columns](#computed-columns). |
| `formula`  | all         | A formula the library writes into every row it adds. Read only, like `computed`. See [formula columns](#formula-columns). |

### Dropdowns from another table

People who edit the sheet should pick a name, not type an id. `dropdownFrom` turns a string column into a dropdown of the values in a column of another Table in the same spreadsheet:

```ts
const Transaction = db.model("transaction", {
  category: { type: "string", dropdownFrom: { table: "category", column: "name" } },
  // the id follows the name, filled by the sheet
  category_id: { type: "string", formula: '=IF({id}="";"";XLOOKUP({category};category[name];category[id];""))' },
});
```

- Set when the model connects with `migrate` on (and on a Table it creates), and kept in step: if the other column moves, the next connection points the dropdown at it again. Nothing is written when it is already right.
- Google accepts only an A1 range here through the API, so the dropdown reads like `='Category'!$B$2:$B`. Other columns' dropdowns written as `=Table[Column]` are sent back in that form too.
- The value is not checked on write: a value that is not in the list is stored and shown with Sheets' warning.
- Plain tabs (`source: "sheet"`) ignore it.

### Computed columns

Mark a column `computed: true` when the sheet fills it, for example a formula or a lookup next to a link column. The model reads it like any field, and never writes it:

- It is left empty on create, and untouched on update and id healing.
- Passing it to `create` or `update` throws `VALIDATION`. It is not part of `CreateInput` or `UpdateInput`.
- It is typed `T | null`, and reads as `null` when the column does not exist.
- It is never added to the sheet by `migrate`: the column, and its formula, are yours.
- It cannot be combined with `required`, `unique`, `default` or `auto` (`SCHEMA`).

```ts
const Transaction = db.model("transaction", {
  account_app_id: { type: "string", required: true },
  account_name: { type: "string", computed: true }, // =XLOOKUP(...) in the sheet
  amount_idr: { type: "number", computed: true },
});
```

A Sheets Table copies its formulas only into rows added empty, so a row the library adds gets none. Use [`formula`](#formula-columns) to have the library write them.

### Formula columns

`formula` defines a column's formula in the schema. The library writes it into every row it adds, so app rows get the same formulas as rows typed in Sheets.

```ts
const Transaction = db.model("transaction", {
  date: { type: "date", required: true },
  category_id: { type: "string", required: true },
  category_name: { type: "string", formula: '=XLOOKUP({category_id};category[id];category[name];"")' },
  amount: { type: "number", required: true },
  label: { type: "string", formula: '=TEXT({date};"yymmdd")&"-"&{id}' },
});
```

- `{column}` is that column's cell in the same row, for example `E7`; `{id}` is the id column's. Braces that hold no name, such as the array literal `{1;2}`, are left as they are. An unknown `{name}` throws `SCHEMA` when the model connects.
- Write the formula as you would type it in that spreadsheet, with its locale's argument separator: `;` in many locales (for example `in_ID`, `de_DE`), `,` in `en_US`. A formula with the wrong separator is stored but shows `#ERROR!`. Structured references to Tables (`category[name]`) work.
- It starts with `=` (`SCHEMA` otherwise). It implies `computed`: read only, typed `T | null`, not accepted in `create` or `update`, and it cannot be combined with `required`, `unique`, `default` or `auto`.
- Unlike `computed`, the column is created (and added by `migrate`) like any other field.
- How it is written: the rows are added first, then the library reads back where each new row landed (by id) and writes its formula cells with the spreadsheet's own parsing. That is one extra read and one extra write per `create`/`createMany`, and only for models with formula fields. Updates never touch formula cells.
- The row returned by `create` has `null` in formula fields. Read the row again to get the computed values.
- Formula and `computed` columns alone never make a row: a row counts only when another cell has a value, so a formula row (or a cleared one) is skipped and never given an id. Still, start formulas with a blank guard, `=IF({id}="";"";…)`, so such a row also looks empty in the sheet.

### Row id and timestamps

**The only column the library adds is the row id.** Nothing else is written to your sheet unless you declare it.

| | |
| --- | --- |
| `id` | Every row has an `id` property (a `string`). It identifies the row for `findById`, `updateById`, `deleteById` and `upsert`. A UUID is generated on create, or pass your own `id` to `create`. `id` is a reserved field name. |
| `idColumn` | Header of the column that holds the id. Default `"id"`. Set it to a column you already have, for example `"TransId"`, and no extra column is added. Do not also declare that column as a field. |
| timestamps | Not added by default. Declare date fields with `auto` to get them. |

```ts
// use the column you already have as the id, and add no timestamps
const Transactions = db.model("Transaction", { Date: { type: "date", required: true }, Amount: "number" }, {
  idColumn: "TransId",
});
await Transactions.create({ id: "T-001", Date: new Date(), Amount: 10 });   // written to the TransId column
const t = await Transactions.findById("T-001");                             // t.id === "T-001"

// timestamps are opt-in: declare them like any other field
const Item = db.model("items", {
  name: "string",
  createdAt: { type: "date", auto: "create" },   // set once, on create
  updatedAt: { type: "date", auto: "update" },   // set on create and refreshed on every update
});
```

Notes:

- With the default `id` column, rows typed in by hand in Sheets get an id assigned the next time the model reads (`healIds`). With a custom `idColumn` this is **off**, so your own ids are never overwritten. A row without an id can still be reached with `where` (for example `update({ Name: "x" }, ...)`), but not with the `...ById` methods.
- You can pass `auto` fields yourself, for example to back-fill old rows. A value you give wins.
- `auto` only works on `"date"` fields.

### Type helpers

```ts
import type { InferRow } from "@mnugrohoe/gsheet-orm";

type ItemRow = InferRow<typeof Item>;
// { id: string;
//   sku: string; name: string; stock: number | null;
//   status: "active" | "retired" | null; meta: unknown; seenAt: Date | null }
```

Also exported: `Row<S>`, `CreateInput<S>`, `UpdateInput<S>`, `Where<R>`, `FindOptions<R>`, `Operator<T>`, `ModelOptions`, `FieldDef`, `Schema`.

---

## Model options

Third argument of `db.model`. Everything is optional.

| Option          | Default  | Description                                                                                         |
| --------------- | -------- | --------------------------------------------------------------------------------------------------- |
| `spreadsheetId` | the `GSheetDB` default | Spreadsheet for this model.                                                           |
| `source`        | `"auto"` | `"auto"`: Table, then plain tab, then create a Table. `"table"`: Tables only. `"sheet"`: plain tab only. |
| `table`         | model name | Table name to look for or create.                                                                 |
| `sheet`         | model name | Tab name to look for or create.                                                                   |
| `create`        | `true`   | Create the tab and table when missing. With `false` a missing one throws `SCHEMA`.                  |
| `migrate`       | `true`   | Add schema columns missing from the header. With `false` a missing column throws `SCHEMA`. **For a Table you already use, prefer `false`** (see [Existing sheets](#existing-sheets-and-sheet-size)). |
| `idColumn`      | `"id"`   | Header of the column that holds the row id. Set it to an existing column such as `"TransId"` to avoid an extra column. See [Row id and timestamps](#row-id-and-timestamps). |
| `healIds`       | `true` (`false` with a custom `idColumn`) | Give an `id` to rows typed in by hand in Sheets, the next time the model reads. Only the id cell and empty `auto` timestamps are written. Set `true` with a custom `idColumn` to heal it too. |
| `generateId`    | `crypto.randomUUID` | `() => string` that makes new ids, on create (when no `id` is given) and when healing. For example `import { v7 } from "uuid"` and `generateId: v7` for ids that sort by creation time. |
| `idPosition`    | `"first"` | Where the id column goes in a Table or tab the library creates, and in `model.arrange()`. `"last"` keeps the columns people read on the left. |
| `cache`         | off      | `{ ttlMs: number }`. See [Caching](#caching).                                                       |
| `driver`        | none     | Custom storage, mostly for tests. See [Testing](#testing).                                          |

```ts
db.model("items", schema);                                 // auto
db.model("items", schema, { source: "table" });            // tables only
db.model("items", schema, { source: "sheet" });            // plain tab only
db.model("items", schema, { table: "tbl_items", sheet: "Items" });
db.model("items", schema, { create: false, migrate: false }); // never changes the spreadsheet structure
```

### `model.source` and `model.sync()`

`await model.sync()` connects to the spreadsheet: it finds or creates the storage and adds missing columns. It runs automatically on the first read or write, so you rarely call it. `model.source` is `"table"`, `"sheet"`, or `undefined` before the first connection.

```ts
await Item.sync();
console.log(Item.source); // "table" or "sheet"
```

### `model.check()`

Compares the spreadsheet with the schema and **writes nothing**: no tab, Table or column is created. Use it before pointing an app at a spreadsheet, or in a script that reports what `sync()` would add.

```ts
const report = await Item.check();
// {
//   model: "items",
//   source: "table",            // "table" | "sheet" | null when neither exists yet
//   missing: ["seenAt"],        // columns the model writes that the header lacks (sync() adds them)
//   missingComputed: [],        // computed columns the header lacks: reads of them come back empty
//   extra: ["notes"],           // header columns the schema does not know; never touched
//   ok: false,                  // true when the storage exists and nothing is missing
//   ordered: true,              // false when the columns are not in schema order (see arrange())
// }
```

A driver you wrote yourself needs `currentHeader()` for `check()`; without it `check()` throws a `CONFIG` error. The built-in drivers and `MemoryDriver` have it.

### `model.arrange()`

Moves the columns into schema order and returns the new header: the fields in the order you declared them (computed ones too), then the columns the schema does not know, with the id column first or last (`idPosition`). It moves whole columns, so data, formulas and references to them move along; nothing is deleted or rewritten. It needs `migrate` on. On a sharded model it arranges every spreadsheet.

```ts
const Item = db.model("items", { name: "string", stock: "number" }, { idPosition: "last" });
(await Item.check()).ordered; // false: the sheet has id, stock, name
await Item.arrange();         // ["name", "stock", "id"]
```

---

## Reading data

### `findMany(options?)`

Returns all matching rows.

```ts
findMany(options?: {
  where?: Where<Row>;
  orderBy?: { field: string; dir?: "asc" | "desc" } | Array<{ field: string; dir?: "asc" | "desc" }>;
  limit?: number;
  offset?: number;
  fresh?: boolean;   // skip the read cache for this call
}): Promise<Row[]>
```

```ts
// everything
await Item.findMany();

// low stock, lowest first, first page of 20
await Item.findMany({
  where: { stock: { lt: 5 }, status: "active" },
  orderBy: { field: "stock" },
  limit: 20,
  offset: 0,
});

// multiple sort keys
await Item.findMany({
  orderBy: [{ field: "status" }, { field: "stock", dir: "desc" }],
});
```

Rows are returned as copies, so changing them never affects the cache.

### `findFirst(where?)`

First match or `null`.

```ts
const item = await Item.findFirst({ sku: "A-001" });
if (!item) throw new Error("not found");
```

### `findById(id)`

Same as `findFirst({ id })`.

```ts
const item = await Item.findById("5f0c...");
```

### `count(where?)`

```ts
const low = await Item.count({ stock: { lt: 5 } }); // number
const all = await Item.count();
```

### where

`where` is one of:

1. **An object** of field to value or operators. All entries must match (AND).
2. **A predicate** `(row) => boolean` for anything else (OR, computed conditions).

```ts
// equality and null
await Item.findMany({ where: { status: "active" } });
await Item.findMany({ where: { seenAt: null } });          // empty cells

// operators
await Item.findMany({ where: { stock: { gte: 1, lte: 10 } } });
await Item.findMany({ where: { name: { contains: "filter" } } });
await Item.findMany({ where: { sku: { in: ["A-1", "A-2"] } } });

// dates
await Item.findMany({ where: { seenAt: { gte: new Date("2026-01-01") } } });

// predicate (OR)
await Item.findMany({ where: (r) => r.stock === 0 || r.status === "retired" });
```

| Operator     | Meaning                                                  |
| ------------ | -------------------------------------------------------- |
| `eq`, `ne`   | equal, not equal                                         |
| `gt`, `gte`, `lt`, `lte` | greater / less than. A `null` value never matches. |
| `in`, `notIn`| value is (not) in the array                              |
| `contains`, `startsWith`, `endsWith` | case-insensitive text match            |

Notes:

- Dates compare by time, so you can pass `Date` objects.
- `json` fields can only be matched with a predicate.
- `where: {}` matches every row. Be careful with `update({}, ...)` and `delete({})`.

### orderBy, limit, offset

- `orderBy` accepts one object or an array. Empty values (`null`) always sort last.
- `offset` and `limit` are applied after sorting. Without `orderBy`, rows come in sheet order.

---

## Writing data

### `create(data)`

Inserts one row and returns it, with its `id` (and any `auto` date fields) filled in.

```ts
const item = await Item.create({ sku: "A-001", name: "Oil filter", stock: 12 });
// { id: "…", sku: "A-001", name: "Oil filter", stock: 12, status: "active",
//   meta: null, seenAt: null }

await Item.create({ sku: "A-002", name: "Belt", meta: { supplier: "PT X", tags: ["fan"] } });
await Item.create({ id: "my-own-id", sku: "A-003", name: "Hose" });
```

Throws `VALIDATION` (missing required, wrong type, value not in `enum`, unknown field) or `UNIQUE`, also when a given `id` already exists or appears twice in one `createMany`.

### `createMany(items)`

Inserts many rows in one API call. All rows are validated before anything is written, so one invalid row means nothing is inserted. Returns the rows in the same order. An empty array returns `[]`.

```ts
const rows = await Item.createMany([
  { sku: "B-1", name: "Gasket" },
  { sku: "B-2", name: "Bearing" },
]);
```

### `update(where, data)`

Updates every matching row and returns the updated rows (empty array if none matched). Only the fields you pass change, fields with `auto: "update"` are refreshed, `undefined` values are ignored, and columns the model does not manage are left untouched.

```ts
const changed = await Item.update({ status: "active", stock: 0 }, { status: "retired" });
console.log(changed.length);

await Item.update({ sku: "A-001" }, { stock: 8, meta: { note: "recount" } });
await Item.update({ sku: "A-001" }, { seenAt: null }); // clear a field
```

Throws `VALIDATION` (also when setting a required field to `null`) or `UNIQUE`. Setting a `unique` field on several rows at once throws `UNIQUE`. `id` cannot be updated.

### `updateById(id, data)`

Like `update` for one row. Returns the updated row, or `null` when the id does not exist.

```ts
const row = await Item.updateById(item.id, { stock: 20 });
```

### `upsert(where, data)`

Updates the first row that matches `where`, or creates a new one. `data` is a full create input. The `id` in `data` is ignored when updating.

```ts
const row = await Item.upsert(
  { sku: "A-001" },
  { sku: "A-001", name: "Oil filter", stock: 3 },
);
```

### `saveMany(rows)`

Writes many rows by `id` after one read of the sheet. A row whose `id` is in the sheet gets the fields you pass and keeps its other cells; a new `id` is added as a row (it needs the required fields). Values you pass for `auto` dates are kept, so rows copied from another store keep their timestamps; an `auto: "update"` field you leave out is stamped now. Returns the rows in the order given. Use it to keep a sheet in step with a database: one call per batch instead of one `updateById` (a read and a write) per row.

```ts
const saved = await Item.saveMany([
  { id: "a-1", stock: 4 },                          // found: only stock changes
  { id: "b-2", sku: "B-002", name: "Air filter" },  // new: added with this id
]);
```

Throws `VALIDATION` for a row without an `id`, an `id` given twice, or a new row missing a required field, and `UNIQUE` like `create` and `update`.

### `delete(where)`

Deletes every matching row and returns how many were removed. In a Table the rows below shift up inside the table's columns. In a plain tab the whole sheet row is removed.

A Table is never emptied: Google cannot add rows to a Table that has only its header. When a delete would remove every row, the top row stays, with its values cleared and its formulas kept, so a formula row stays one. A Table that has only its header gets one empty row back on the next insert.

```ts
const removed = await Item.delete({ status: "retired" }); // number
await Item.delete((r) => (r.stock ?? 0) < 0);
```

### `deleteById(id)`

Returns `true` if a row was deleted, `false` if the id did not exist.

```ts
const ok = await Item.deleteById(item.id);
```

### `importMany(rows)`

Same as `createMany`. Ids and values you give (including `auto` date fields) are kept as they are, and defaults, validation and `unique` still apply. Use it when you move or back-fill rows, for example to copy data between spreadsheets.

```ts
const Item = db.model("items", {
  sku: "string",
  name: "string",
  createdAt: { type: "date", auto: "create" },
});

await Item.importMany([
  { id: "legacy-1", sku: "OLD-1", name: "Old part", createdAt: new Date("2020-05-01") },
]);
```

### Behavior to know

- Every update and delete reads the sheet first to find the rows, so each costs at least two API calls.
- Updates are partial. Only the cells of the fields you pass, plus `auto: "update"` timestamps, are written. Formulas, `computed` columns and columns outside the schema keep their content, and a hand edit to another field of the same row is not overwritten.
- There are no transactions. Two writers at the same time can race.
- Values are written raw, so a string like `=1+1` is stored as text and never runs as a formula.

---

## Sharding (one model over many spreadsheets)

Use sharding when one logical table is split over several spreadsheets by a date or number field, for example one spreadsheet per year range. You declare the spreadsheets once on the `GSheetDB`, and mark the models that are split with `partitionBy`. Everything else is the normal `db.model` API.

```ts
const db = new GSheetDB({
  spreadsheetId: process.env.SS_MASTER!, // used by models without partitionBy
  shards: [
    { spreadsheetId: process.env.SS_2022_2023!, years: [2022, 2023], label: "2022-23" },
    { spreadsheetId: process.env.SS_2024!, years: [2024, 2024], label: "2024" },
    { spreadsheetId: process.env.SS_2025!, years: [2025, null], label: "2025+" }, // open-ended
  ],
});

// split: rows go to the spreadsheet whose range contains their date
const Orders = db.model(
  "orders",
  {
    orderNo: { type: "string", required: true, unique: true },
    customerId: "string",
    date: { type: "date", required: true },
    total: { type: "number", default: 0 },
  },
  { partitionBy: "date" },
);

// not split: same call, stored in the master spreadsheet
const Customers = db.model("customers", { name: "string", tier: "string" });
```

A model can also bring its own shard list, which replaces the one on `GSheetDB` for that model:

```ts
db.model("logs", { seq: { type: "number", required: true } }, {
  partitionBy: "seq",
  shards: [
    { spreadsheetId: "a", to: 100000 },
    { spreadsheetId: "b", from: 100000 },
  ],
});
// db.sharded("logs", schema, { partitionBy: "seq", shards: [...] }) does the same
```

### Options

Shards are declared in `new GSheetDB({ shards })` (or `shards` in the model options, or `db.sharded`).

On the model, `partitionBy` turns sharding on. The model accepts every [model option](#model-options) except `spreadsheetId` and `driver`, plus:

| Option        | Description                                                                                         |
| ------------- | --------------------------------------------------------------------------------------------------- |
| `partitionBy` | Field the rows are split by. Must be a `"date"` or `"number"` field. Make it `required`, or give it `auto` or `default`: when `create` leaves it out, that value picks the spreadsheet.            |
| `shards`      | Optional. Replaces the `GSheetDB` shards for this model only.                                       |
| `concurrency` | Optional. Max spreadsheets queried at the same time. Default: the `GSheetDB` value, else `4`.       |

`partitionBy` without any shards (on the `GSheetDB` or on the model) throws `CONFIG`. `partitionBy` together with `spreadsheetId` also throws `CONFIG`.

Shard definition:

| Field           | Description                                                                                         |
| --------------- | --------------------------------------------------------------------------------------------------- |
| `spreadsheetId` | The spreadsheet for this range.                                                                     |
| `years`         | Date fields only. `[from, to]` whole years, inclusive, in UTC. `[2025, null]` is open-ended.        |
| `from` / `to`   | Alternative to `years`, for dates or numbers. `from` is inclusive, `to` is exclusive. Either can be omitted. |
| `label`         | Name used in errors and in `shardsFor()`. Defaults to the spreadsheet id.                           |
| `table`, `sheet`| Per-shard names, for example `sheet: "Orders 2024"`.                                                |
| `driver`        | Custom driver for this shard (tests).                                                               |

Ranges must not overlap (`SCHEMA` error). Gaps are allowed, but writing a row that falls in a gap throws `SHARD`.

### Methods

A sharded model has the same methods as a normal model: `findMany`, `findFirst`, `findById`, `count`, `create`, `createMany`, `importMany`, `saveMany`, `update`, `updateById`, `upsert`, `delete`, `deleteById`, `join`, `sync`. The differences:

| Method | Behavior |
| ------ | -------- |
| `create`, `createMany`, `importMany` | Each row goes to the spreadsheet that owns its partition value. Results come back in input order. If one spreadsheet fails after another succeeded, the earlier inserts stay. |
| `findMany`, `count`, `findFirst`, `update`, `delete` | Only spreadsheets that can match the `where` on the partition field are touched (`eq`, `in`, `gt`, `gte`, `lt`, `lte`). Any other `where`, or a predicate function, touches all of them. |
| `findMany` over several | Rows are merged, then `orderBy`, `offset` and `limit` apply to the whole result. Without `orderBy` you get range order. |
| `findById(id, hint?)`, `updateById(id, data, hint?)`, `deleteById(id, hint?)` | An id does not tell which spreadsheet holds it, so they search from newest to oldest. Pass a partition value as `hint` to read only one spreadsheet. |
| `update` that changes the partition field | The row moves to the spreadsheet that now owns it. It is inserted there first and deleted from the old one after, so a failure leaves a duplicate and not a loss. The `id` and all other values are kept, and `auto: "update"` fields are refreshed. |
| `saveMany(rows, { previous })` | Each row goes to the spreadsheet that owns its partition value, updated there or added. A row added to one spreadsheet may still sit in the one that owned its old value: that copy is deleted after the write, so a failure leaves a duplicate, not a loss. `previous` names, by id, the partition value a row had before (`null` for a new row), so only that spreadsheet is searched; a row it does not name is looked for in every other spreadsheet. Every row needs the partition field. |
| `upsert` | Looks for a match in the candidate spreadsheets, otherwise creates in the right one. |

```ts
// writes are routed by date
await Orders.create({ orderNo: "SO-1", date: new Date("2024-03-01"), total: 100 }); // → 2024 spreadsheet

// only the 2025+ spreadsheet is read
await Orders.findMany({ where: { date: { gte: new Date("2025-01-01") } } });

// across years: merged, then sorted and limited as a whole
await Orders.findMany({ orderBy: { field: "total", dir: "desc" }, limit: 10 });

// fast lookup when you know roughly when it was created
await Orders.findById(id, new Date("2024-06-01"));

// moving a row by changing its date
await Orders.updateById(id, { date: new Date("2025-02-01") });
```

### Paging, newest first (`findPage`, `pages`, `findLatest`)

`findMany` over all years reads every spreadsheet. For "latest rows" screens, "load more" buttons and exports, use `findPage`. It reads the newest spreadsheet first and only moves to the next one when the current one is used up, so old years are not read unless the user keeps going.

```ts
const page1 = await Orders.findPage({ pageSize: 20 });
page1.rows;        // the 20 newest orders
page1.cursor;      // pass it back for the next page, null when there is nothing more
page1.hasMore;     // true when cursor is set
page1.readShards;  // ["2025+"]  which spreadsheets this call read

const page2 = await Orders.findPage({ pageSize: 20, cursor: page1.cursor });
```

| Option     | Default  | Description                                                                                          |
| ---------- | -------- | ---------------------------------------------------------------------------------------------------- |
| `where`    | none     | Same filters as `findMany`. Spreadsheets that cannot match are never read. Use the same `where` for every page. |
| `pageSize` | `20`     | Rows per page.                                                                                       |
| `cursor`   | none     | The `cursor` of the previous page.                                                                   |
| `order`    | `"desc"` | `"desc"`: newest first. `"asc"`: oldest first. Always by the partition field, ties by `id`.          |
| `fill`     | `true`   | `true`: if a spreadsheet runs out mid-page, read the next one to fill the page. `false`: return the short page and read the next spreadsheet on the next call. |
| `fresh`    | `false`  | Skip the read cache.                                                                                 |

How many reads it costs (3 spreadsheets: 2025+ with 5 rows, 2024 with 4, 2022-23 with 3):

| Call                                  | Spreadsheets read |
| ------------------------------------- | ----------------- |
| first page, `pageSize: 3`             | 2025+ only        |
| second page (2 rows left, then 1 more)| 2025+ and 2024    |
| a page that ends exactly at the boundary | 2025+ only. The next spreadsheet is read on the next call. |

Good to know:

- **The cursor is a position, not an offset.** Rows added or removed between two calls do not create duplicates or gaps. It is an opaque string, safe to put in a URL.
- **`hasMore` can be a "maybe".** When the current spreadsheet is used up and older ones exist, the library does not read them just to find out. The next call can then return an empty page with `cursor: null`.
- **The order is fixed** to the partition field (ties by `id`), because that is what makes it possible to read one spreadsheet at a time. For another sort order use `findMany`.
- **Each call reads the spreadsheet again** (1 request for a plain tab, about 2 for a Table). Turn on the model `cache` and paging through one spreadsheet reads it once, however many pages.
- **Rows need an id.** The cursor is built from the id of the last row on the page. If that row has no id (a row typed by hand when `healIds` is off), `findPage` throws `VALIDATION` instead of looping. Fill the id column, or set `healIds: true`.
- `findPage`, `pages` and `findLatest` exist on sharded models only.

```ts
// cache so "load more" does not read the same spreadsheet again
const Orders = db.model("orders", schema, { partitionBy: "date", cache: { ttlMs: 60_000 } });
```

**Next.js "load more":**

```ts
// app/api/orders/route.ts
import { NextResponse } from "next/server";
import { Orders } from "@/lib/db";

export async function GET(req: Request) {
  const cursor = new URL(req.url).searchParams.get("cursor"); // null on the first call
  return NextResponse.json(await Orders.findPage({ pageSize: 20, cursor }));
}
// client: fetch(`/api/orders?cursor=${page.cursor}`) while page.cursor is not null
```

**`pages(options)`** walks the pages lazily as an async iterator. It does not read the next spreadsheet until you ask for the next page, so `break` stops reading.

```ts
for await (const rows of Orders.pages({ pageSize: 100, where: { date: { gte: new Date("2024-01-01") } } })) {
  await process(rows);
  if (done) break; // older spreadsheets are never read
}
```

**`findLatest(limit?, { where?, fresh? })`** returns the newest `limit` rows (default 20), reading as few spreadsheets as needed.

```ts
const latest = await Orders.findLatest(10);
```

### Inspecting

```ts
Orders.shardsFor({ date: { gte: new Date("2025-02-01") } });
// [{ spreadsheetId: "…", label: "2025+" }]   which spreadsheets this query would touch

Orders.sources;
// [{ label: "2022-23", source: "sheet" }, { label: "2024", source: "table" }, …]

await Orders.sync(); // connect every spreadsheet now

await Orders.check();
// [{ shard: "2024", spreadsheetId: "…", source: "table", missing: [], missingComputed: [], extra: [], ok: true }, …]
// model.check() for every spreadsheet, read-only
```

Each spreadsheet resolves its own storage, so an old spreadsheet that is still a plain tab and a new one that uses a Table work together.

### Limits

- There are no cross-spreadsheet transactions.
- `unique` is checked inside one spreadsheet only, not across all of them.
- Reading across all spreadsheets costs one read per spreadsheet. Filter on the partition field whenever you can.

---

## Joins

`join` combines two models in memory. It works between normal and sharded models, on the same or different spreadsheets. It is a method on every model, and also a standalone function.

```ts
const Customer = db.model(
  "customers",
  { name: { type: "string", required: true }, tier: "string" },
  { spreadsheetId: process.env.SS_MASTER },
);
```

### `model.join(other, options)` and `join(left, right, options)`

| Option       | Description                                                                                         |
| ------------ | --------------------------------------------------------------------------------------------------- |
| `on`         | `[leftField, rightField]`. Rows match when the two values are equal. `null` never matches.          |
| `as`         | Property that receives the joined data. It must not be a field of the left model.                   |
| `type`       | `"left"` (default) keeps left rows without a match. `"inner"` drops them.                           |
| `many`       | `false` (default): `as` is the first match or `null`. `true`: `as` is an array of all matches.      |
| `where`      | Filter on the left model. Prunes spreadsheets when the left model is sharded.                       |
| `rightWhere` | Filter on the right model.                                                                          |
| `orderBy`    | Sorts the left rows (and so the result).                                                            |
| `limit`, `offset` | Applied to the final result.                                                                   |

How it runs: it reads the left rows (with `where`), collects their key values, then reads only the right rows whose key appears on the left. If the right model is sharded on the field you join on, only the needed spreadsheets are read.

```ts
// many-to-one (left join): every order, with its customer or null
const rows = await Orders.join(Customer, {
  on: ["customerId", "id"],
  as: "customer",
  where: { date: { gte: new Date("2025-01-01") } },
  orderBy: { field: "date", dir: "desc" },
  limit: 50,
});
rows[0].customer?.name;

// inner join: unmatched orders are dropped, `customer` is typed non-null
const matched = await Orders.join(Customer, {
  on: ["customerId", "id"],
  as: "customer",
  type: "inner",
});
matched[0].customer.name;

// one-to-many: each customer with all their orders from every year
const withOrders = await Customer.join(Orders, {
  on: ["id", "customerId"],
  as: "orders",
  many: true,
});
withOrders[0].orders.length;

// filter the right side
await Orders.join(Customer, {
  on: ["customerId", "id"],
  as: "customer",
  type: "inner",
  rightWhere: { tier: "gold" },
});

// standalone
import { join } from "@mnugrohoe/gsheet-orm";
await join(Orders, Customer, { on: ["customerId", "id"], as: "customer" });
```

The result type is the left row plus the `as` property, fully typed.

Notes:

- Without `many: true`, a left row with several matches gets the first one.
- A join result is plain data, not a model. To join three models, do two joins and merge in code, or join the smaller pair first.
- It is an in-memory hash join, so the usual size limits apply.

---

## Existing sheets and sheet size

**Your sheet is changed as little as possible.** The library adds the row id column (or uses your `idColumn`), plus the columns you declare. It never adds timestamp columns on its own. Columns that are not in your schema are left alone on updates.

**The sheet grows by itself.** Google sheets have a fixed grid (1000 rows and 26 columns by default). When a table or tab reaches the bottom or the right edge, the library adds rows or columns before it writes, so inserts and new columns do not fail:

| Situation | What happens |
| --------- | ------------ |
| Table or tab is at the bottom of the grid | 100 extra rows are added when needed (then a Table or tab keeps growing as usual) |
| A new column does not fit on the right | The needed columns are added, then the column is written |
| Google still reports "exceeds grid limits" | Rows are added once and the write is retried once |

**Adding a column to an existing Table.** With `migrate: true` the library writes the new header cell and extends the table range to the right. It does not resend your existing column definitions (dropdowns that point at other tables, types), so they stay as they are. The new column gets the default column type in Sheets. If Google refuses, you get a `SCHEMA` error that names the columns and says what to do.

For a Table you already use, the safest setup is: create every column yourself, then use

```ts
db.model("Transaction", schema, {
  table: "Transaction", // the exact table name in your sheet
  idColumn: "TransId",  // a column you already have, no extra id column
  create: false,        // never create tabs or tables
  migrate: false,       // never change the table, fail with a clear error instead
});
```

Rows below a Table are not moved by the library. If other data sits right under your table, leave some free rows or move it.

---

## Caching

By default every read goes to Google. For read-heavy pages, turn on a per-model cache.

```ts
const Item = db.model("items", schema, { cache: { ttlMs: 5000 } });

await Item.findMany();                  // reads from Google
await Item.findMany();                  // served from memory for 5 seconds
await Item.findMany({ fresh: true });   // skips the cache
await Item.create({ sku: "X", name: "x" }); // writes always read fresh and clear the cache
```

The cache lives in the memory of one server process. Writes from another process, another serverless instance, or by hand in Sheets are only seen after the TTL passes. On serverless platforms treat it as a short-lived helper, not shared state.

---

## Errors

Every error the library throws is a `GSheetError` with a `code`.

| Code         | When                                                                                                   |
| ------------ | ------------------------------------------------------------------------------------------------------ |
| `CONFIG`     | Missing credentials, or no `spreadsheetId` for a model.                                                |
| `SCHEMA`     | Reserved field name, bad shard setup, missing tab/table/column when `create`/`migrate` is off, a tab with data but no Table in `source: "table"` mode. |
| `VALIDATION` | Missing required value, wrong type, value not in `enum`, unknown field, invalid date.                   |
| `UNIQUE`     | A `unique` field (or `id`) would be duplicated.                                                        |
| `SHARD`      | No shard covers the partition value.                                                                   |
| `API`        | Google returned an error after retries. `error.cause` holds the original error.                        |

```ts
import { GSheetError } from "@mnugrohoe/gsheet-orm";

try {
  await Item.create({ sku: "A-001", name: "Duplicate" });
} catch (err) {
  if (err instanceof GSheetError && err.code === "UNIQUE") {
    // show "SKU already exists"
  } else {
    throw err;
  }
}
```

---

## Testing

`@mnugrohoe/gsheet-orm/testing` exports `MemoryDriver`, an in-memory replacement for Google, so your own tests never touch the network.

```ts
import { GSheetDB } from "@mnugrohoe/gsheet-orm";
import { MemoryDriver } from "@mnugrohoe/gsheet-orm/testing";

const db = new GSheetDB(); // no credentials needed
const Item = db.model("items", schema, { driver: new MemoryDriver() });

await Item.create({ sku: "T-1", name: "Test" });
```

| `MemoryDriver` option | Description                                                                 |
| --------------------- | --------------------------------------------------------------------------- |
| `kind`                | `"sheet"` (default) or `"table"`. Changes how dates are stored, like the real thing. |
| `header`, `rows`      | Seed data, to test rows or extra columns added by hand.                     |

For sharded models give each shard its own driver:

```ts
const Orders = db.sharded("orders", schema, {
  partitionBy: "date",
  shards: [
    { spreadsheetId: "a", years: [2024, 2024], driver: new MemoryDriver() },
    { spreadsheetId: "b", years: [2025, null], driver: new MemoryDriver({ kind: "table" }) },
  ],
});
```

---

## Advanced

Most apps never need these.

- **`db.apiFor(spreadsheetId)`** returns a `SheetsApi` with `listSheets`, `batchUpdate`, `getValues`, `updateValues`, `batchUpdateValues`, `appendValues`. It retries like the models do.
- **Custom storage.** Implement the exported `Driver` interface (`init`, `read`, `append`, `update`, `remove`, plus `kind` and `dateFormat`) and pass it as `driver`. In `update`, a cell that is `undefined` must be left untouched (`RowUpdate`); `cellRuns(values)` splits a row into the runs to write. `TableDriver`, `SheetDriver` and `resolveDriver` are exported too.
- **Own driver.** `append` and `update` may receive a `FormulaCell` (`{ formula }`, see `isFormula` and `renderFormula`). `append` leaves those cells empty; `update` writes them parsed like typing.
- **Own HTTP client.** `SheetsApiLike` is the small interface the drivers need. `batchUpdateValues(data, input?)` takes `"USER_ENTERED"` for formula cells. Pass it to `resolveDriver` if you want a different transport. Its optional `formulaMask(range)` tells which cells hold a formula; without it, emptying a Table clears its kept row completely.

---

## Recipes

### Next.js: one shared `db`

Keep a single instance, also across hot reloads in development.

```ts
// lib/db.ts
import { GSheetDB } from "@mnugrohoe/gsheet-orm";

const g = globalThis as unknown as { __gsheetDb?: GSheetDB };

export const db = (g.__gsheetDb ??= new GSheetDB({ spreadsheetId: process.env.SHEET_ID! }));

export const Item = db.model("items", {
  sku: { type: "string", required: true, unique: true },
  name: { type: "string", required: true },
  stock: { type: "number", default: 0 },
});
```

### Next.js: route handler

```ts
// app/api/items/route.ts
import { NextResponse } from "next/server";
import { GSheetError } from "@mnugrohoe/gsheet-orm";
import { Item } from "@/lib/db";

export async function GET(req: Request) {
  const q = new URL(req.url).searchParams.get("q") ?? "";
  const items = await Item.findMany({
    where: q ? { name: { contains: q } } : undefined,
    orderBy: { field: "name" },
    limit: 50,
  });
  return NextResponse.json(items);
}

export async function POST(req: Request) {
  try {
    const body = await req.json();
    return NextResponse.json(await Item.create(body), { status: 201 });
  } catch (err) {
    if (err instanceof GSheetError && (err.code === "VALIDATION" || err.code === "UNIQUE")) {
      return NextResponse.json({ error: err.message }, { status: 400 });
    }
    throw err;
  }
}
```

### Next.js: server action

```ts
"use server";
import { revalidatePath } from "next/cache";
import { Item } from "@/lib/db";

export async function addItem(formData: FormData) {
  await Item.create({
    sku: String(formData.get("sku")),
    name: String(formData.get("name")),
  });
  revalidatePath("/items");
}
```

If a page reads data at build time and should be fresh on every request, add `export const dynamic = "force-dynamic"` to that page.

### Pagination

```ts
const pageSize = 20;
const page = 3;
const [rows, total] = await Promise.all([
  Item.findMany({ orderBy: { field: "name" }, limit: pageSize, offset: (page - 1) * pageSize }),
  Item.count(),
]);
const pages = Math.ceil(total / pageSize);
```

### Soft delete

```ts
const Doc = db.model("docs", {
  title: "string",
  status: { type: "string", enum: ["active", "archived"] as const, default: "active" },
});

await Doc.updateById(id, { status: "archived" });          // "delete"
await Doc.findMany({ where: { status: "active" } });       // normal reads
```

### Split an existing table into year spreadsheets

```ts
// Old: the model on the single big spreadsheet. Orders: the sharded model (same fields).
const rows = await Old.findMany();

// importMany keeps the id and every value, and puts each row in the spreadsheet of its date
await Orders.importMany(rows);

console.log(await Orders.count(), "rows imported");
```

Check the counts, then switch your app from `Old` to `Orders`. `Old` is left untouched, so you can delete it later by hand.
