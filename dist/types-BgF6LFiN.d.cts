/**
 * A formula to write with the spreadsheet's own parsing (USER_ENTERED). `{{col:N}}` in it is replaced
 * by the cell of header column N in the row being written, for example `E7`.
 */
interface FormulaCell {
    formula: string;
}
type Cell = string | number | boolean | null | FormulaCell;
declare const isFormula: (c: unknown) => c is FormulaCell;
/** Replaces `{{col:N}}` with the A1 cell of header column N in row `rowNum`. */
declare function renderFormula(template: string, rowNum: number, letterOf: (index: number) => string): string;
type DateFormat = "serial" | "iso";
interface ColumnSpec {
    name: string;
    type: FieldType;
    enum?: readonly string[];
    dropdownFrom?: {
        table: string;
        column: string;
    };
}
/**
 * One row to update. `values` follows the header order. A cell that is `undefined` (or past the end
 * of the array) is left untouched in the sheet, so formulas and columns the model does not own survive.
 * `null` clears the cell.
 */
interface RowUpdate {
    rowNum: number;
    values: (Cell | undefined)[];
}
/** Contiguous runs of cells to write in one row: `start` is the 0-based column offset. */
declare function cellRuns(values: (Cell | undefined)[]): {
    start: number;
    cells: Cell[];
}[];
interface RawRow {
    /** 1-based row number in the spreadsheet. */
    rowNum: number;
    values: unknown[];
}
/** Storage backend for one model: a Sheets Table, a plain tab, or an in-memory fake. */
interface Driver {
    readonly kind: "table" | "sheet";
    /** How Date values are written. Tables use real date serials, plain tabs use ISO strings. */
    readonly dateFormat: DateFormat;
    /** Locate or create the storage, make sure all columns exist, return the header (column order). */
    init(columns: ColumnSpec[], opts: {
        migrate: boolean;
    }): Promise<string[]>;
    /** All data rows (header and footer excluded). May include blank rows. */
    read(): Promise<RawRow[]>;
    /**
     * Optional: the range `read()` would fetch and how to turn its values into rows, so `db.readMany` can fetch the ranges of
     * many models in one request. `range` is null when there is nothing to fetch (a Table with no body rows).
     */
    readPlan?(): Promise<{
        range: string | null;
        rows(values: unknown[][]): RawRow[];
    }>;
    append(rows: Cell[][]): Promise<void>;
    /** Writes only the given cells of each row. See `RowUpdate`. */
    update(rows: RowUpdate[]): Promise<void>;
    remove(rowNums: number[]): Promise<void>;
    /**
     * The header as it is now, without creating or changing anything; null when the Table or tab does
     * not exist. Used by `model.check()`. Optional, so drivers written before 0.7.0 still compile.
     */
    currentHeader?(): Promise<string[] | null>;
    /**
     * Moves the columns into `order` (names; columns not named keep their order after the named ones)
     * and returns the new header. Optional: used by `model.arrange()`.
     */
    arrange?(order: string[]): Promise<string[]>;
}

/** What `model.check()` found. Read-only: nothing in the spreadsheet is created or changed. */
interface StructureCheck {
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
type FieldType = "string" | "number" | "boolean" | "date" | "json";
interface FieldDef {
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
    dropdownFrom?: {
        table: string;
        column: string;
    };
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
type Schema = Record<string, FieldType | FieldDef>;
type TypeName<F> = F extends FieldType ? F : F extends {
    type: infer T;
} ? T : never;
type EnumOf<F> = F extends {
    enum: readonly (infer E)[];
} ? E : never;
type Base<T> = T extends "string" ? string : T extends "number" ? number : T extends "boolean" ? boolean : T extends "date" ? Date : unknown;
type ValueOf<F> = ([EnumOf<F>] extends [never] ? Base<TypeName<F>> : EnumOf<F>) | (F extends {
    computed: true;
} | {
    formula: string;
} ? null : F extends {
    required: true;
} ? never : F extends {
    auto: "create" | "update";
} ? never : null);
/** Keys of fields the model writes (every field except `computed` and `formula` ones). */
type WritableKeys<S extends Schema> = {
    [K in keyof S]: S[K] extends {
        computed: true;
    } | {
        formula: string;
    } ? never : K;
}[keyof S];
type SystemFields = {
    id: string;
};
type Row<S extends Schema> = SystemFields & {
    -readonly [K in keyof S]: ValueOf<S[K]>;
};
type RequiredKeys<S extends Schema> = {
    [K in WritableKeys<S>]: S[K] extends {
        required: true;
    } ? (S[K] extends {
        default: unknown;
    } ? never : K) : never;
}[WritableKeys<S>];
type CreateInput<S extends Schema> = {
    id?: string;
} & {
    [K in RequiredKeys<S>]: ValueOf<S[K]>;
} & {
    [K in Exclude<WritableKeys<S>, RequiredKeys<S>>]?: ValueOf<S[K]>;
};
type UpdateInput<S extends Schema> = {
    -readonly [K in WritableKeys<S>]?: ValueOf<S[K]>;
};
/** A row for `saveMany`: its `id`, and the fields to write. A new id must also carry the required fields. */
type SaveInput<S extends Schema> = {
    id: string;
} & UpdateInput<S>;
type InferRow<M> = M extends {
    readonly __schema?: infer S extends Schema;
} ? Row<S> : never;
type Operator<T> = {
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
type Where<R> = {
    [K in keyof R]?: R[K] | Operator<NonNullable<R[K]>>;
} | ((row: R) => boolean);
type OrderBy<R> = {
    field: keyof R & string;
    dir?: "asc" | "desc";
};
interface FindOptions<R> {
    where?: Where<R>;
    /** Skip the read cache for this call. */
    fresh?: boolean;
    orderBy?: OrderBy<R> | OrderBy<R>[];
    limit?: number;
    offset?: number;
}
interface ModelOptions {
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
    cache?: {
        ttlMs: number;
    } | false;
    /** Custom storage driver (mainly for tests, see "gsheet-orm/testing"). */
    driver?: Driver;
}

export { type CreateInput as C, type Driver as D, type FindOptions as F, type InferRow as I, type ModelOptions as M, type OrderBy as O, type Row as R, type Schema as S, type UpdateInput as U, type Where as W, type StructureCheck as a, type SaveInput as b, type DateFormat as c, type ColumnSpec as d, type RawRow as e, type Cell as f, type RowUpdate as g, type FieldDef as h, type FieldType as i, type FormulaCell as j, type Operator as k, type SystemFields as l, type WritableKeys as m, cellRuns as n, isFormula as o, renderFormula as r };
