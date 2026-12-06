import type { Driver } from "./drivers/driver.js";

/** What `model.check()` found. Read-only: nothing in the spreadsheet is created or changed. */
export interface StructureCheck {
  model: string;
  /** "table" or "sheet" where the model's data lives, null when neither exists yet. */
  source: "table" | "sheet" | null;
  /** Columns the model writes (the id column, plain and formula fields) that the header lacks. */
  missing: string[];
  /** Computed (sheet-owned) columns the header lacks: reads of them come back empty. */
  missingComputed: string[];
  /** Header columns the schema does not know. Kept and never touched by the model. */
  extra: string[];
  /** True when the storage exists and nothing is missing. */
  ok: boolean;
  /** False when the columns are not in schema order (see `idPosition` and `model.arrange()`). */
  ordered: boolean;
}

export type FieldType = "string" | "number" | "boolean" | "date" | "json";

export interface FieldDef {
  type: FieldType;
  required?: boolean;
  unique?: boolean;
  /** A value, or a function returning one. Applied on create when the field is undefined. */
  default?: unknown;
  /** string fields only. Validated on write; becomes a dropdown column in Table mode. */
  enum?: readonly string[];
  /**
   * string fields only, Table mode only. The column becomes a dropdown of the values in a column of
   * another Table in the same spreadsheet, for example `{ table: "category", column: "name" }`, so a
   * person editing the sheet picks a name instead of typing an id. Set when the model connects (with
   * `migrate` on) and kept in step if the other column moves. The value is not checked on write.
   */
  dropdownFrom?: { table: string; column: string };
  /**
   * date fields only. Filled in by the library:
   * "create": set to now when the row is created.
   * "update": set to now when the row is created and on every update.
   * Nothing is added to your sheet unless you declare such a field.
   */
  auto?: "create" | "update";
  /**
   * Read-only column filled by the sheet, for example a formula or a lookup.
   * The model reads it but never writes it: not on create, update or id healing, and it is not
   * accepted in create or update input. It cannot be combined with required, unique, default or auto.
   * A computed column is never added by the library; when it is missing from the sheet it reads as null.
   */
  computed?: boolean;
  /**
   * A formula the library writes into this column for every row it adds. It implies `computed`
   * (read only, never in create or update input) and the column is created like any other.
   * Write it the way you would type it in this spreadsheet, with its locale's argument separator
   * (`;` in many locales, `,` in en_US). `{column}` is that column's cell in the same row, and
   * `{id}` the id column's. Example: `=XLOOKUP({category_id};Category[id];Category[name];"")`.
   */
  formula?: string;
}

export type Schema = Record<string, FieldType | FieldDef>;

type TypeName<F> = F extends FieldType ? F : F extends { type: infer T } ? T : never;
type EnumOf<F> = F extends { enum: readonly (infer E)[] } ? E : never;
type Base<T> = T extends "string"
  ? string
  : T extends "number"
    ? number
    : T extends "boolean"
      ? boolean
      : T extends "date"
        ? Date
        : unknown;

export type ValueOf<F> = ([EnumOf<F>] extends [never] ? Base<TypeName<F>> : EnumOf<F>) |
  (F extends { computed: true } | { formula: string }
    ? null
    : F extends { required: true }
      ? never
      : F extends { auto: "create" | "update" }
        ? never
        : null);

/** Keys of fields the model writes (every field except `computed` and `formula` ones). */
export type WritableKeys<S extends Schema> = {
  [K in keyof S]: S[K] extends { computed: true } | { formula: string } ? never : K;
}[keyof S];

export type SystemFields = { id: string };

export type Row<S extends Schema> = SystemFields & { -readonly [K in keyof S]: ValueOf<S[K]> };

type RequiredKeys<S extends Schema> = {
  [K in WritableKeys<S>]: S[K] extends { required: true } ? (S[K] extends { default: unknown } ? never : K) : never;
}[WritableKeys<S>];

export type CreateInput<S extends Schema> = { id?: string } & {
  [K in RequiredKeys<S>]: ValueOf<S[K]>;
} & { [K in Exclude<WritableKeys<S>, RequiredKeys<S>>]?: ValueOf<S[K]> };

export type UpdateInput<S extends Schema> = { -readonly [K in WritableKeys<S>]?: ValueOf<S[K]> };

/** A row for `saveMany`: its `id`, and the fields to write. A new id must also carry the required fields. */
export type SaveInput<S extends Schema> = { id: string } & UpdateInput<S>;

export type InferRow<M> = M extends { readonly __schema?: infer S extends Schema } ? Row<S> : never;

export type Operator<T> = {
  eq?: T;
  ne?: T;
  gt?: T;
  gte?: T;
  lt?: T;
  lte?: T;
  in?: readonly T[];
  notIn?: readonly T[];
  contains?: string;
  startsWith?: string;
  endsWith?: string;
};

export type Where<R> =
  | { [K in keyof R]?: R[K] | Operator<NonNullable<R[K]>> }
  | ((row: R) => boolean);

export type OrderBy<R> = { field: keyof R & string; dir?: "asc" | "desc" };

export interface FindOptions<R> {
  where?: Where<R>;
  /** Skip the read cache for this call. */
  fresh?: boolean;
  orderBy?: OrderBy<R> | OrderBy<R>[];
  limit?: number;
  offset?: number;
}

export interface ModelOptions {
  /** Spreadsheet for this model. Defaults to the GSheetDB's spreadsheetId. */
  spreadsheetId?: string;
  /**
   * Where the data lives.
   * - "auto"  (default): a Sheets Table named `table` if it exists, else a tab named `sheet`,
   *                      else a new tab + Table is created.
   * - "table": Tables only. Never falls back to a plain tab that already holds data.
   * - "sheet": plain tab only (header in row 1).
   */
  source?: "auto" | "table" | "sheet";
  /** Table name. Defaults to the model name. */
  table?: string;
  /** Tab name. Defaults to the model name. */
  sheet?: string;
  /** Create the tab / table when missing. Default true. */
  create?: boolean;
  /** Add schema columns that are missing from the header. Default true. */
  migrate?: boolean;
  /**
   * Name of the column that holds the row id (the `id` property). Default "id".
   * Point it at a column you already have, for example "TransId", and no extra id column is added.
   * Do not also declare that column as a field in the schema.
   */
  idColumn?: string;
  /**
   * Assign an id to rows added by hand in Sheets (they have none), so they can be found by id.
   * Default true with the default "id" column, false when you set `idColumn` (your own ids are not overwritten).
   */
  healIds?: boolean;
  /**
   * Makes the id of a new row: used on create when no id is given, and when healing ids.
   * Default `crypto.randomUUID()` (UUID v4). Pass for example uuid's `v7` for ids that sort by creation time.
   */
  generateId?: () => string;
  /**
   * Where the id column goes when the library creates the Table or tab, and when `model.arrange()`
   * orders the columns. "first" (default) or "last", to keep the columns people read on the left.
   */
  idPosition?: "first" | "last";
  /** In-memory read cache. Writes always read fresh and invalidate it. */
  cache?: { ttlMs: number } | false;
  /** Custom storage driver (mainly for tests, see "gsheet-orm/testing"). */
  driver?: Driver;
}
