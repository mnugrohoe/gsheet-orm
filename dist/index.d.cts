import { sheets_v4 } from '@googleapis/sheets';
import { W as Where, O as OrderBy, S as Schema, M as ModelOptions, a as StructureCheck, F as FindOptions, R as Row, C as CreateInput, U as UpdateInput, b as SaveInput, D as Driver, c as DateFormat, d as ColumnSpec, e as RawRow, f as Cell, g as RowUpdate } from './types-BgF6LFiN.cjs';
export { h as FieldDef, i as FieldType, j as FormulaCell, I as InferRow, k as Operator, l as SystemFields, m as WritableKeys, n as cellRuns, o as isFormula, r as renderFormula } from './types-BgF6LFiN.cjs';

interface ClientOptions {
    /** Default spreadsheet. Optional when every model passes its own (or uses shards). */
    spreadsheetId?: string;
    /** Service-account credentials. Defaults to env GOOGLE_SERVICE_ACCOUNT_EMAIL / GOOGLE_PRIVATE_KEY. */
    credentials?: {
        clientEmail: string;
        privateKey: string;
    };
    /** Bring your own auth client (GoogleAuth, JWT, OAuth2Client...). Takes precedence over credentials. */
    auth?: unknown;
    /** Retry on 429 / 5xx with exponential backoff. Default { retries: 4, baseDelayMs: 500 }. */
    retry?: {
        retries?: number;
        baseDelayMs?: number;
    } | false;
    /**
     * Stop waiting for one API request after this many milliseconds. Default 60000; `false` waits as long
     * as Google takes. A request that times out is not retried (a write may still have landed) and throws
     * GSheetError API.
     */
    timeoutMs?: number | false;
    /**
     * Called after every HTTP request to the Sheets API, retries included (each one counts against
     * Google's per-minute quota): to count reads and writes, watch 429s, or time requests. An error
     * thrown here is ignored.
     */
    onRequest?: (event: RequestEvent) => void;
    /**
     * Reuse a spreadsheet's layout (its tabs and Tables, one `listSheets` read) for this many milliseconds.
     * Every read of a Table needs the layout, since its row range grows, so a job that reads many Tables of one
     * spreadsheet spends most of its read quota on it. Any write through this client forgets the layout at
     * once; a hand edit that adds or moves rows can be missed for up to this long. Default 0: fetched on
     * every read, though reads running at the same time share one request.
     */
    metaTtlMs?: number;
}
/** One HTTP request to the Sheets API, as `ClientOptions.onRequest` sees it. */
interface RequestEvent {
    spreadsheetId: string;
    /** The SheetsApi method, such as "getValues" or "batchUpdate". */
    method: string;
    /** Google counts read and write requests against separate per-minute quotas. */
    kind: "read" | "write";
    /** 0 for the first try, 1 for the first retry, and so on. */
    attempt: number;
    /** The HTTP status: 200 on success, 429 when over quota; undefined for a network error or a timeout. */
    status: number | undefined;
    /** How long the request took, in milliseconds. */
    ms: number;
}
interface TableRange {
    sheetId: number;
    startRowIndex: number;
    endRowIndex: number;
    startColumnIndex: number;
    endColumnIndex: number;
}
interface TableMeta {
    tableId: string;
    name: string;
    sheetTitle: string;
    range: TableRange;
    columnProperties: any[];
    hasFooter: boolean;
    /** Size of the sheet grid the table sits on (rows / columns), when known. */
    gridRows?: number;
    gridColumns?: number;
}
interface SheetMeta {
    sheetId: number;
    title: string;
    tables: TableMeta[];
    /** Size of the grid, when known. A sheet cannot hold data outside of it. */
    rowCount?: number;
    columnCount?: number;
}
/** The slice of the Sheets API this library uses. Implemented by SheetsApi; fakeable in tests. */
interface SheetsApiLike {
    listSheets(): Promise<SheetMeta[]>;
    batchUpdate(requests: unknown[]): Promise<any>;
    getValues(range: string): Promise<unknown[][]>;
    /** Optional: many ranges in one request (`db.readMany`); one array of rows per range, in order. */
    batchGetValues?(ranges: string[]): Promise<unknown[][][]>;
    updateValues(range: string, values: unknown[][]): Promise<void>;
    /** `input` "USER_ENTERED" parses the values like typing (used for formulas only). Default "RAW". */
    batchUpdateValues(data: {
        range: string;
        values: unknown[][];
    }[], input?: "RAW" | "USER_ENTERED"): Promise<void>;
    appendValues(range: string, values: unknown[][]): Promise<void>;
    /**
     * Optional: which cells of a range hold a formula (true) rather than a value. Rendered values cannot
     * tell `=1+1` from the text "=1+1". Used to keep formulas when a Table's last row is emptied.
     */
    formulaMask?(range: string): Promise<boolean[][]>;
}
type SheetsGetter = () => sheets_v4.Sheets;
declare class SheetsApi implements SheetsApiLike {
    readonly spreadsheetId: string;
    private getSheets;
    private retries;
    private baseDelayMs;
    private onRequest;
    private metaTtlMs;
    private layout?;
    constructor(opts: ClientOptions & {
        spreadsheetId: string;
    }, shared?: SheetsGetter);
    private report;
    private get api();
    private call;
    listSheets(): Promise<SheetMeta[]>;
    private fetchSheets;
    batchUpdate(requests: unknown[]): Promise<any>;
    getValues(range: string): Promise<unknown[][]>;
    /** Many ranges in one read request: one array of rows per range, in the order asked. */
    batchGetValues(ranges: string[]): Promise<unknown[][][]>;
    updateValues(range: string, values: unknown[][]): Promise<void>;
    batchUpdateValues(data: {
        range: string;
        values: unknown[][];
    }[], input?: "RAW" | "USER_ENTERED"): Promise<void>;
    formulaMask(range: string): Promise<boolean[][]>;
    /** Copies one tab, with its formats and charts, to the end of another spreadsheet (copyTo). */
    copySheetTo(sheetId: number, destinationSpreadsheetId: string): Promise<{
        sheetId: number;
        title: string;
    }>;
    /** The charts on each tab (id and position), by sheet id. */
    listSheetCharts(): Promise<Map<number, {
        chartId: number;
        position: any;
    }[]>>;
    /** A range as typed: formulas as text (in the spreadsheet's locale), other cells as their values. */
    getFormulas(range: string): Promise<unknown[][]>;
    /** One tab's properties, charts and pivot tables (with the cell each pivot table starts in). */
    sheetDetails(title: string): Promise<{
        properties: any;
        charts: any[];
        pivots: {
            row: number;
            column: number;
            pivotTable: any;
        }[];
    }>;
    appendValues(range: string, values: unknown[][]): Promise<void>;
}

interface CopySheetsOptions {
    /** Spreadsheet to copy from. */
    from: string;
    /** Spreadsheet to copy into. Default: the GSheetDB's default spreadsheet. */
    to?: string;
    /**
     * Tabs to copy: a title, or `{ sheet, title }` to give the copy another name. They are copied
     * together, so formulas, charts and pivot tables that point from one to another keep working.
     */
    sheets: (string | {
        sheet: string;
        title?: string;
    })[];
    /**
     * Text changes for every formula, applied in order: `[find, replace]`. A string find replaces every
     * occurrence; a RegExp follows its own flags. Use them to point formulas at the destination's
     * tables, for example `["Account[Amount IDR]", "account[balance_idr]"]`.
     */
    replace?: ReadonlyArray<readonly [string | RegExp, string]>;
    /**
     * Source tabs that are not copied but have a counterpart in the destination, by title:
     * `{ Transaction: "transaction" }`. Charts and pivot tables that read them are pointed at the counterpart.
     */
    sheetMap?: Record<string, string>;
    /**
     * Rewrites a pivot table before it is written, for example to point it at another range or other
     * column offsets. Sheet ids are already mapped. Return null to leave that pivot table out.
     */
    pivot?: (pivotTable: any, at: {
        sheet: string;
        row: number;
        column: number;
    }) => any | null;
    /**
     * Rewrites a chart that reads another tab before it is rebuilt, for example to point a series at other
     * columns. Gets `{ spec, position }` with sheet ids already mapped, and `at.title(sheetId)`, the title
     * of a destination tab. Return null to leave the chart as Google copied it.
     */
    chart?: (chart: any, at: {
        sheet: string;
        title: (sheetId: number) => string | undefined;
    }) => any | null;
    /** Replace a tab with the same title in the destination. Default false: such a tab is an error. */
    overwrite?: boolean;
}
interface CopySheetsResult {
    sheets: {
        title: string;
        sheetId: number;
    }[];
    /** Formula cells written. */
    formulas: number;
    /** Charts that could not be added, with Google's reason. */
    skippedCharts: {
        sheet: string;
        reason: string;
    }[];
}

/** Anything with findMany: a Model, a ShardedModel, or your own wrapper. */
interface Queryable<R> {
    findMany(opts?: {
        where?: Where<R>;
        orderBy?: OrderBy<R> | OrderBy<R>[];
    }): Promise<R[]>;
}
type JoinType = "left" | "inner";
interface JoinOptions<L, R, As extends string, Many extends boolean, T extends JoinType> {
    /** [field on the left model, field on the right model] */
    on: [keyof L & string, keyof R & string];
    /** Property that receives the joined row(s). */
    as: As;
    /** "left" keeps unmatched left rows (default), "inner" drops them. */
    type?: T;
    /** true: `as` is an array of all matches. false (default): the first match, or null. */
    many?: Many;
    where?: Where<L>;
    rightWhere?: Where<R>;
    orderBy?: OrderBy<L> | OrderBy<L>[];
    limit?: number;
    offset?: number;
}
type Joined<L, R, As extends string, Many extends boolean, T extends JoinType> = L & {
    [K in As]: Many extends true ? R[] : T extends "inner" ? R : R | null;
};
/**
 * Hash join between any two models, including models on different spreadsheets.
 * Reads the left side first, then only the right rows whose key appears on the left.
 */
declare function join<L extends object, R extends object, As extends string, Many extends boolean = false, T extends JoinType = "left">(left: Queryable<L>, right: Queryable<R>, opts: JoinOptions<L, R, As, Many, T>): Promise<Joined<L, R, As, Many, T>[]>;

declare class Model<S extends Schema = Schema> {
    readonly name: string;
    private readonly opts;
    private readonly getApi;
    /** Phantom field used by InferRow. Never set at runtime. */
    readonly __schema?: S;
    private readonly fields;
    private readonly idColumn;
    private readonly autoFields;
    private readonly computedFields;
    /** Fields with a `formula`, and their template once the header is known (`{{col:N}}` placeholders). */
    private readonly formulaFields;
    private formulas;
    /** Columns the model reads: the id column and every field. */
    private readonly managed;
    /** Columns the model writes: the id column and every field that is not computed. */
    private readonly writable;
    private readonly types;
    /** Columns the model may create or add to the sheet (computed ones are owned by the sheet). */
    private readonly columns;
    private driver?;
    private header;
    private ready?;
    private cache?;
    /** Rows fetched ahead by `db.readMany`: the next read takes them once, unless they are older than `until`. */
    private primed?;
    constructor(name: string, schema: S, opts: ModelOptions, getApi: () => SheetsApiLike);
    /** A new row id, from `generateId` when given. */
    private newId;
    /** "table" or "sheet" once connected (after the first call or sync()). */
    get source(): "table" | "sheet" | undefined;
    /**
     * Compares the spreadsheet with the schema without writing anything: whether the Table or tab
     * exists, and which columns are missing or extra. Use it to check a spreadsheet before pointing an
     * app at it, or in a script that reports differences.
     */
    check(): Promise<StructureCheck>;
    /**
     * The column order of the schema: the fields as declared (computed ones too), then columns the
     * schema does not know, with the id column first or last (`idPosition`).
     */
    private orderFor;
    /**
     * Moves the columns into schema order (see `orderFor`) and returns the new header. Data, formulas
     * and references to the columns move with them; nothing is deleted. Needs `migrate` on.
     */
    arrange(): Promise<string[]>;
    /** Connects, creates the tab/table if allowed and adds missing columns. Runs automatically. */
    sync(): Promise<void>;
    private init;
    /**
     * `{column}` -> `{{col:N}}` (N = header position). `{id}` is the id column. Braces that do not hold a
     * name, such as the array literal `{1;2}`, are left alone; an unknown name is a SCHEMA error.
     */
    private compileFormula;
    /** Property name of a column: the id column is exposed as `id`. */
    private prop;
    private typeOf;
    private toRow;
    /** A whole new row. Columns the model does not write are left empty. */
    private toCells;
    /**
     * Only the cells of `keys` (property names). Every other cell is `undefined`, which the drivers
     * leave untouched, so formulas and columns the model does not own are never overwritten.
     */
    private toPatch;
    private load;
    private invalidate;
    /**
     * For `db.readMany`: connects, and says which range this model would read, with a function that takes the fetched values. Null
     * when there is nothing to fetch (the model's cache is fresh, the driver cannot plan a read, or the Table is empty).
     * @internal
     */
    prefetch(maxAgeMs: number): Promise<{
        api: SheetsApiLike;
        range: string;
        take: (values: unknown[][]) => void;
    } | null>;
    private normalize;
    private requireValue;
    private assertKnown;
    /**
     * `inserting`: every record is a new row, so any existing row (or an earlier record of the batch)
     * with the same value is a conflict, even with the same id. Otherwise a record may keep its own value.
     */
    private assertUnique;
    findMany(opts?: FindOptions<Row<S>>): Promise<Row<S>[]>;
    findFirst(where?: Where<Row<S>>): Promise<Row<S> | null>;
    findById(id: string): Promise<Row<S> | null>;
    count(where?: Where<Row<S>>): Promise<number>;
    create(data: CreateInput<S>): Promise<Row<S>>;
    createMany(items: CreateInput<S>[]): Promise<Row<S>[]>;
    /**
     * Same as `createMany`. Given ids and values (including `auto` date fields) are kept as they are,
     * which is what you want when moving or back-filling rows, for example when splitting a table into shards.
     */
    importMany(rows: CreateInput<S>[]): Promise<Row<S>[]>;
    private insert;
    /**
     * Writes the formula cells of the rows just added. Google may place appended rows in an empty row
     * of the table, so the row numbers are read back by id first instead of being guessed.
     */
    private writeFormulas;
    update(where: Where<Row<S>>, data: UpdateInput<S>): Promise<Row<S>[]>;
    private applyUpdate;
    /** Each target row gets its own patch, in one write. A given `auto` date wins over "now". */
    private applyPatches;
    /**
     * Writes many rows by id after one read: a row whose id is in the sheet gets the fields given (its
     * other cells stay as they are), a new id is added as a row. Values given for `auto` dates are kept,
     * so copying rows from another store keeps their timestamps. Returns the rows in the order given.
     */
    saveMany(rows: SaveInput<S>[]): Promise<Row<S>[]>;
    /** `saveMany`, also telling which ids were added. Used by sharded models to move rows. @internal */
    saveSplit(rows: SaveInput<S>[]): Promise<{
        rows: Row<S>[];
        created: Set<string>;
    }>;
    private requireId;
    updateById(id: string, data: UpdateInput<S>): Promise<Row<S> | null>;
    /** Updates the first match, or creates a new row when nothing matches. */
    upsert(where: Where<Row<S>>, data: CreateInput<S>): Promise<Row<S>>;
    /** Deletes all matching rows and returns how many were removed. */
    delete(where: Where<Row<S>>): Promise<number>;
    deleteById(id: string): Promise<boolean>;
    /** Joins this model with another one (also across spreadsheets). See `join`. */
    join<R extends object, As extends string, Many extends boolean = false, T extends JoinType = "left">(other: Queryable<R>, opts: JoinOptions<Row<S>, R, As, Many, T>): Promise<Joined<Row<S>, R, As, Many, T>[]>;
}

interface ShardDef {
    spreadsheetId: string;
    /** Inclusive start of the range (Date, ISO string or number). Omit for "everything before `to`". */
    from?: Date | string | number;
    /** Exclusive end of the range. Omit for open-ended (for example the current year onwards). */
    to?: Date | string | number;
    /** Shorthand for date fields: whole years, inclusive, in UTC. `[2023, 2024]`, or `[2025, null]` for open-ended. */
    years?: [number, number | null];
    /** Name used in errors and in `shardsFor()`. */
    label?: string;
    /** Per-shard overrides, e.g. a tab called "items_2024". */
    table?: string;
    sheet?: string;
    /** Custom driver for this shard (tests). */
    driver?: Driver;
}
interface ShardedOptions extends Omit<ModelOptions, "spreadsheetId" | "driver"> {
    /** Field the rows are split by. Must be a "date" or "number" field in the schema. */
    partitionBy: string;
    shards: ShardDef[];
    /** Max spreadsheets queried in parallel. Default 4. */
    concurrency?: number;
}
interface FindPageOptions<R> {
    where?: Where<R>;
    /** Rows per page. Default 20. */
    pageSize?: number;
    /** `cursor` of the previous page. Omit or pass null for the first page. */
    cursor?: string | null;
    /** "desc" (default): newest spreadsheet and newest rows first. "asc": oldest first. */
    order?: "asc" | "desc";
    /**
     * true (default): when a spreadsheet runs out mid-page, read the next one to fill the page.
     * false: return the short page as it is, and read the next spreadsheet on the next call.
     */
    fill?: boolean;
    /** Skip the read cache. */
    fresh?: boolean;
}
interface Page<R> {
    rows: R[];
    /** Pass this as `cursor` to get the next page. null means there is nothing more to read. */
    cursor: string | null;
    /** true when `cursor` is set. Older spreadsheets that were not read yet count as "maybe more". */
    hasMore: boolean;
    /** Labels of the spreadsheets that were read for this page. */
    readShards: string[];
}
/** Options of `db.model` when the model is split over the db-level (or its own) shards. */
type PartitionedModelOptions = Omit<ShardedOptions, "shards"> & {
    /** Overrides the shards declared on GSheetDB for this model only. */
    shards?: ShardDef[];
};
/**
 * One logical model stored over several spreadsheets, split by a date or number field.
 * Writes go to the shard that owns the row, reads only touch the shards that can match,
 * and results from several shards are merged (sorted, offset and limited as a whole).
 */
declare class ShardedModel<S extends Schema = Schema> {
    readonly name: string;
    readonly __schema?: S;
    private readonly shards;
    private readonly field;
    private readonly fieldType;
    private readonly limit;
    private readonly autoUpdate;
    private readonly computed;
    /** How the partition field is filled on create when the input leaves it out. */
    private readonly fill;
    constructor(name: string, schema: S, opts: ShardedOptions, getApi: (spreadsheetId: string) => SheetsApiLike);
    private key;
    private shardFor;
    private pick;
    /** Which spreadsheets a query with this `where` would touch. Handy to check pruning. */
    shardsFor(where?: Where<Row<S>>): {
        spreadsheetId: string;
        label: string;
    }[];
    /** "table" or "sheet" for each spreadsheet, in range order (undefined until connected). */
    get sources(): {
        label: string;
        source: "table" | "sheet" | undefined;
    }[];
    /** Connects every spreadsheet (creates missing tabs/tables, adds missing columns). */
    sync(): Promise<void>;
    /** `model.arrange()` on every spreadsheet: the columns into schema order. */
    arrange(): Promise<void>;
    /** `model.check()` for every spreadsheet, read-only; each report names its shard. */
    check(): Promise<(StructureCheck & {
        shard: string;
        spreadsheetId: string;
    })[]>;
    findMany(opts?: FindOptions<Row<S>>): Promise<Row<S>[]>;
    findFirst(where?: Where<Row<S>>): Promise<Row<S> | null>;
    /** Scans newest to oldest. Pass a partition value as `hint` to read a single spreadsheet. */
    findById(id: string, hint?: unknown): Promise<Row<S> | null>;
    private findByIdIn;
    count(where?: Where<Row<S>>): Promise<number>;
    /**
     * Cursor paging over the spreadsheets, newest first by default.
     *
     * It reads only the newest spreadsheet until its rows are used up, then moves on to the
     * next one, so a "latest rows" screen costs one spreadsheet read and old years are never
     * touched unless the user keeps paging. Rows are ordered by the partition field, ties by id.
     *
     * The cursor is a position (not an offset), so rows added or removed between two calls do
     * not cause duplicates or gaps. Turn on the model `cache` to avoid re-reading the same
     * spreadsheet for every page.
     */
    findPage(opts?: FindPageOptions<Row<S>>): Promise<Page<Row<S>>>;
    private isAfter;
    /** Walks all pages lazily. Stop early with `break` and the remaining spreadsheets are never read. */
    pages(opts?: Omit<FindPageOptions<Row<S>>, "cursor">): AsyncGenerator<Row<S>[], void, undefined>;
    /** The newest `limit` rows (default 20), reading as few spreadsheets as possible. */
    findLatest(limit?: number, opts?: {
        where?: Where<Row<S>>;
        fresh?: boolean;
    }): Promise<Row<S>[]>;
    create(data: CreateInput<S>): Promise<Row<S>>;
    /**
     * Routes each item to its spreadsheet. Spreadsheets cannot share a transaction, so if one
     * spreadsheet fails after another succeeded, the earlier inserts stay.
     */
    createMany(items: CreateInput<S>[]): Promise<Row<S>[]>;
    /**
     * Same as `createMany`: given ids and values (including `auto` date fields) are kept as they are.
     * Handy to split an existing table over the shards.
     */
    importMany(rows: CreateInput<S>[]): Promise<Row<S>[]>;
    private insertRouted;
    update(where: Where<Row<S>>, data: UpdateInput<S>): Promise<Row<S>[]>;
    updateById(id: string, data: UpdateInput<S>, hint?: unknown): Promise<Row<S> | null>;
    /**
     * Updating the partition field moves the row to the spreadsheet that now owns it:
     * it is inserted there first and deleted from the old one afterwards, so a failure
     * leaves a duplicate rather than losing data.
     */
    private updateIn;
    /**
     * `saveMany` routed by the partition field: each row is written to the spreadsheet that owns its value,
     * updated there when its id is found, added otherwise. A row added to a spreadsheet may still sit in the
     * one that owned its old value; that copy is deleted after the write, so a failure leaves a duplicate,
     * not a loss. `previous` names, by id, the partition value a row had before (`null`: the row is new),
     * so only that spreadsheet is searched; rows it does not name are looked for in every other one.
     */
    saveMany(rows: SaveInput<S>[], opts?: {
        previous?: Record<string, unknown>;
    }): Promise<Row<S>[]>;
    upsert(where: Where<Row<S>>, data: CreateInput<S>): Promise<Row<S>>;
    delete(where: Where<Row<S>>): Promise<number>;
    deleteById(id: string, hint?: unknown): Promise<boolean>;
    /** Joins with another model. The other side can be sharded too. See `join`. */
    join<R extends object, As extends string, Many extends boolean = false, T extends JoinType = "left">(other: Queryable<R>, opts: JoinOptions<Row<S>, R, As, Many, T>): Promise<Joined<Row<S>, R, As, Many, T>[]>;
}

interface GSheetDBOptions extends ClientOptions {
    /**
     * Spreadsheets this database is split over, by range (for example one per year).
     * Models opt in with `db.model(name, schema, { partitionBy: "field" })`.
     * Models without `partitionBy` keep using `spreadsheetId`.
     */
    shards?: ShardDef[];
    /** Max spreadsheets queried in parallel by sharded models. Default 4. */
    concurrency?: number;
}
declare class GSheetDB {
    private readonly opts;
    private readonly apis;
    private readonly getSheets;
    constructor(opts?: GSheetDBOptions);
    /** API handle for one spreadsheet. All spreadsheets share a single Google login. */
    apiFor(spreadsheetId: string): SheetsApi;
    /** API handle for the default spreadsheet. */
    get api(): SheetsApi;
    /**
     * Define a model. It has the same methods whether or not it is sharded.
     *
     * - Without `partitionBy`: one spreadsheet (`options.spreadsheetId`, else the default one).
     *   It binds to a Sheets Table named `name`, falls back to a tab named `name`, and creates a
     *   Table when neither exists.
     * - With `partitionBy`: rows are split over the shards declared on `GSheetDB`
     *   (or on this model) by that date or number field, and routed automatically.
     */
    model<const S extends Schema>(name: string, schema: S, opts: PartitionedModelOptions): ShardedModel<S>;
    model<const S extends Schema>(name: string, schema: S, opts?: ModelOptions): Model<S>;
    /**
     * Reads many models ahead in as few requests as it can: the ranges of the models in one spreadsheet go out in one
     * `values.batchGet`, and each model keeps its rows for its next read (once, and only for `maxAgeMs`, 5 s by default).
     * A page that needs ten models spends one read request on their rows instead of ten. Sharded models read as usual
     * (their rows sit in several spreadsheets); a model with a fresh `cache` is left alone. Nothing changes for the
     * code that reads afterwards: `findMany` and the rest work the same, they just find the rows ready.
     */
    readMany(models: (Model<any> | ShardedModel<any>)[], opts?: {
        maxAgeMs?: number;
    }): Promise<void>;
    /**
     * Copies tabs from another spreadsheet (a report, a dashboard) into this one, with formats, charts and
     * pivot tables, and repairs the references copyTo breaks. See `CopySheetsOptions`.
     */
    copySheets(opts: CopySheetsOptions): Promise<CopySheetsResult>;
    /**
     * Same as `db.model(name, schema, { partitionBy, shards })`, always with the shards given here.
     * Use it when this model has its own shard list.
     */
    sharded<const S extends Schema>(name: string, schema: S, opts: ShardedOptions): ShardedModel<S>;
}

type ErrorCode = "CONFIG" | "SCHEMA" | "VALIDATION" | "UNIQUE" | "SHARD" | "API";
declare class GSheetError extends Error {
    readonly code: ErrorCode;
    constructor(code: ErrorCode, message: string, options?: {
        cause?: unknown;
    });
}

interface ResolveSpec {
    name: string;
    source: "auto" | "table" | "sheet";
    table?: string;
    sheet?: string;
    create: boolean;
}
/**
 * Picks the storage backend. Tables always win:
 *   1. a Table named `table` (anywhere in the spreadsheet)
 *   2. a plain tab named `sheet`        (auto / sheet only)
 *   3. create tab + Table               (auto / table) or tab only (sheet)
 */
declare function resolveDriver(api: SheetsApiLike, spec: ResolveSpec): Promise<Driver>;

interface TableDriverConfig {
    tableName: string;
    tabName: string;
    /** false = the table does not exist yet and init() must create it. */
    existing: boolean;
}
/** Stores rows in a Google Sheets Table (header + typed columns + auto-expanding range). */
declare class TableDriver implements Driver {
    private readonly api;
    private readonly cfg;
    readonly kind: "table";
    readonly dateFormat: DateFormat;
    private tableId?;
    private meta?;
    /** Every sheet as of the last fetchMeta(): the dropdown sources are looked up here, with no extra read. */
    private sheets;
    constructor(api: SheetsApiLike, cfg: TableDriverConfig);
    init(columns: ColumnSpec[], { migrate }: {
        migrate: boolean;
    }): Promise<string[]>;
    arrange(order: string[]): Promise<string[]>;
    /**
     * Points every `dropdownFrom` column at its source column, as an A1 range (Google accepts only that
     * form through the API, not `=Table[Column]`). The Table's column properties are sent whole, so the
     * other columns' dropdowns are sent back too, with any `=Table[Column]` turned into A1 the same way.
     */
    private syncDropdowns;
    private createTable;
    currentHeader(): Promise<string[] | null>;
    private fetchMeta;
    private readHeader;
    /**
     * Extends the table to the right to make room for new columns.
     *
     * Only the table `range` is updated. The definitions of the existing columns (dropdowns that point
     * at other tables, column types, ...) are not sent back, because Google rejects some of them in the
     * form it returns them (for example `=Person[Name]`). New columns get the default column type in Sheets.
     */
    private addColumns;
    readPlan(): Promise<{
        range: string | null;
        rows(values: unknown[][]): RawRow[];
    }>;
    read(): Promise<RawRow[]>;
    private width;
    append(rows: Cell[][]): Promise<void>;
    update(rows: RowUpdate[]): Promise<void>;
    remove(rowNums: number[]): Promise<void>;
    private clearKeepingFormulas;
}

interface SheetDriverConfig {
    tabName: string;
    /** false = the tab does not exist yet and init() must create it (when create is allowed). */
    existing: boolean;
    create: boolean;
}
/** Stores rows in a plain tab: header in row 1, data from row 2. */
declare class SheetDriver implements Driver {
    private readonly api;
    private readonly cfg;
    readonly kind: "sheet";
    readonly dateFormat: DateFormat;
    private sheetId?;
    private width;
    constructor(api: SheetsApiLike, cfg: SheetDriverConfig);
    private get q();
    currentHeader(): Promise<string[] | null>;
    init(columns: ColumnSpec[], { migrate }: {
        migrate: boolean;
    }): Promise<string[]>;
    arrange(order: string[]): Promise<string[]>;
    readPlan(): Promise<{
        range: string | null;
        rows(values: unknown[][]): RawRow[];
    }>;
    read(): Promise<RawRow[]>;
    append(rows: Cell[][]): Promise<void>;
    update(rows: RowUpdate[]): Promise<void>;
    remove(rowNums: number[]): Promise<void>;
}

export { Cell, type ClientOptions, ColumnSpec, type CopySheetsOptions, type CopySheetsResult, CreateInput, DateFormat, Driver, type ErrorCode, FindOptions, type FindPageOptions, GSheetDB, type GSheetDBOptions, GSheetError, type JoinOptions, type JoinType, type Joined, Model, ModelOptions, OrderBy, type Page, type PartitionedModelOptions, type Queryable, RawRow, type RequestEvent, Row, RowUpdate, SaveInput, Schema, type ShardDef, ShardedModel, type ShardedOptions, SheetDriver, type SheetMeta, SheetsApi, type SheetsApiLike, StructureCheck, TableDriver, type TableMeta, UpdateInput, Where, join, resolveDriver };
