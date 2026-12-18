import { randomUUID } from "node:crypto";
import type { SheetsApiLike } from "./client.js";
import { deserialize, serialize } from "./codec.js";
import type { Cell, ColumnSpec, Driver, RawRow } from "./drivers/driver.js";
import { moveColumnRequests } from "./drivers/arrange.js";
import { resolveDriver } from "./drivers/resolve.js";
import { GSheetError } from "./errors.js";
import { join, type Joined, type JoinOptions, type JoinType, type Queryable } from "./join.js";
import { matches, norm, sortRows } from "./query.js";
import type {
  CreateInput,
  FieldDef,
  FieldType,
  FindOptions,
  ModelOptions,
  Row,
  Schema,
  StructureCheck,
  SaveInput,
  UpdateInput,
  Where,
} from "./types.js";

const RESERVED = ["id"];

interface Loaded<S extends Schema> {
  row: Row<S>;
  rowNum: number;
}

type Rec = Record<string, unknown>;

export class Model<S extends Schema = Schema> {
  /** Phantom field used by InferRow. Never set at runtime. */
  declare readonly __schema?: S;

  private readonly fields: Record<string, FieldDef>;
  private readonly idColumn: string;
  private readonly autoFields: string[];
  private readonly computedFields: string[];
  /** Fields with a `formula`, and their template once the header is known (`{{col:N}}` placeholders). */
  private readonly formulaFields: string[];
  private formulas = new Map<string, string>();
  /** Columns the model reads: the id column and every field. */
  private readonly managed: Set<string>;
  /** Columns the model writes: the id column and every field that is not computed. */
  private readonly writable: Set<string>;
  private readonly types: Map<string, FieldType>;
  /** Columns the model may create or add to the sheet (computed ones are owned by the sheet). */
  private readonly columns: ColumnSpec[];
  private driver?: Driver;
  private header: string[] = [];
  private ready?: Promise<void>;
  private cache?: { at: number; rows: Loaded<S>[] };
  /** Rows fetched ahead by `db.readMany`: the next read takes them once, unless they are older than `until`. */
  private primed?: { raw: RawRow[]; until: number };

  constructor(
    readonly name: string,
    schema: S,
    private readonly opts: ModelOptions,
    private readonly getApi: () => SheetsApiLike,
  ) {
    this.idColumn = opts.idColumn ?? "id";
    this.fields = {};
    for (const [key, def] of Object.entries(schema)) {
      if (RESERVED.includes(key)) {
        throw new GSheetError("SCHEMA", `[${name}] "${key}" is reserved: it is the row id`);
      }
      if (key === this.idColumn) {
        throw new GSheetError(
          "SCHEMA",
          `[${name}] "${key}" is the idColumn, so it is the row's \`id\` property. Remove it from the schema.`,
        );
      }
      let f: FieldDef = typeof def === "string" ? { type: def } : def;
      if (f.formula !== undefined) {
        if (typeof f.formula !== "string" || !f.formula.trim().startsWith("=")) {
          throw new GSheetError("SCHEMA", `[${name}] "${key}": formula must be a string that starts with "="`);
        }
        f = { ...f, computed: true }; // the library writes it, nobody else does
      }
      if (f.dropdownFrom && (f.type !== "string" || f.computed || f.enum)) {
        throw new GSheetError("SCHEMA", `[${name}] "${key}": dropdownFrom needs a plain string field (not computed, formula or enum)`);
      }
      if (f.auto && f.type !== "date") {
        throw new GSheetError("SCHEMA", `[${name}] "${key}": auto needs a date field`);
      }
      if (f.computed) {
        const clash = (["required", "unique", "default", "auto"] as const).filter(
          (o) => f[o] !== undefined && f[o] !== false,
        );
        if (clash.length) {
          throw new GSheetError(
            "SCHEMA",
            `[${name}] "${key}" is computed (filled by the sheet), so it cannot have: ${clash.join(", ")}`,
          );
        }
      }
      this.fields[key] = f;
    }
    this.autoFields = Object.keys(this.fields).filter((k) => this.fields[k]!.auto);
    this.computedFields = Object.keys(this.fields).filter((k) => this.fields[k]!.computed);
    this.formulaFields = Object.keys(this.fields).filter((k) => this.fields[k]!.formula !== undefined);
    const idSpec: ColumnSpec = { name: this.idColumn, type: "string" };
    // computed columns belong to the sheet; formula columns are written by the library, so they are created too
    const fieldSpecs: ColumnSpec[] = Object.entries(this.fields)
      .filter(([, f]) => !f.computed || f.formula !== undefined)
      .map(([n, f]) => ({ name: n, type: f.type, enum: f.enum, dropdownFrom: f.dropdownFrom }));
    this.columns = opts.idPosition === "last" ? [...fieldSpecs, idSpec] : [idSpec, ...fieldSpecs];
    this.types = new Map<string, FieldType>([
      [this.idColumn, "string"],
      ...Object.entries(this.fields).map(([n, f]) => [n, f.type] as [string, FieldType]),
    ]);
    this.managed = new Set(this.types.keys());
    this.writable = new Set(this.columns.map((c) => c.name));
  }

  /** A new row id, from `generateId` when given. */
  private newId(): string {
    return this.opts.generateId ? this.opts.generateId() : randomUUID();
  }

  /* ------------------------------ setup ------------------------------ */

  /** "table" or "sheet" once connected (after the first call or sync()). */
  get source(): "table" | "sheet" | undefined {
    return this.driver?.kind;
  }

  /**
   * Compares the spreadsheet with the schema without writing anything: whether the Table or tab
   * exists, and which columns are missing or extra. Use it to check a spreadsheet before pointing an
   * app at it, or in a script that reports differences.
   */
  async check(): Promise<StructureCheck> {
    const o = this.opts;
    const expected = this.columns.map((c) => c.name);
    const computed = this.computedFields.filter((k) => this.fields[k]!.formula === undefined);
    const absent: StructureCheck = { model: this.name, source: null, missing: expected, missingComputed: computed, extra: [], ok: false, ordered: false };
    let driver = o.driver;
    if (!driver) {
      try {
        driver = await resolveDriver(this.getApi(), {
          name: this.name,
          source: o.source ?? "auto",
          table: o.table,
          sheet: o.sheet,
          create: false,
        });
      } catch (e) {
        if (e instanceof GSheetError && e.code === "SCHEMA") return absent;
        throw e;
      }
    }
    if (!driver.currentHeader) {
      throw new GSheetError("CONFIG", `[${this.name}] this driver cannot be checked: it has no currentHeader()`);
    }
    const header = await driver.currentHeader();
    if (header === null) return absent;
    const order = this.orderFor(header);
    const known = new Set([...expected, ...this.computedFields]);
    const missing = expected.filter((c) => !header.includes(c));
    return {
      model: this.name,
      source: driver.kind,
      missing,
      missingComputed: computed.filter((c) => !header.includes(c)),
      extra: header.filter((c) => c && !known.has(c)),
      ok: missing.length === 0,
      ordered: moveColumnRequests(0, 0, header, order).requests.length === 0,
    };
  }

  /**
   * The column order of the schema: the fields as declared (computed ones too), then columns the
   * schema does not know, with the id column first or last (`idPosition`).
   */
  private orderFor(header: string[]): string[] {
    const fields = Object.keys(this.fields);
    const known = new Set([this.idColumn, ...fields]);
    const extras = header.filter((c) => c && !known.has(c));
    return this.opts.idPosition === "last" ? [...fields, ...extras, this.idColumn] : [this.idColumn, ...fields, ...extras];
  }

  /**
   * Moves the columns into schema order (see `orderFor`) and returns the new header. Data, formulas
   * and references to the columns move with them; nothing is deleted. Needs `migrate` on.
   */
  async arrange(): Promise<string[]> {
    await this.sync();
    const driver = this.driver!;
    if (this.opts.migrate === false) {
      throw new GSheetError("CONFIG", `[${this.name}] arrange() changes the sheet: it needs migrate on`);
    }
    if (!driver.arrange) throw new GSheetError("CONFIG", `[${this.name}] this driver cannot arrange columns`);
    this.header = await driver.arrange(this.orderFor(this.header));
    this.formulas = new Map(this.formulaFields.map((k) => [k, this.compileFormula(k, this.fields[k]!.formula!)]));
    this.invalidate();
    return this.header;
  }

  /** Connects, creates the tab/table if allowed and adds missing columns. Runs automatically. */
  sync(): Promise<void> {
    this.ready ??= this.init().catch((e) => {
      this.ready = undefined; // allow retry
      throw e;
    });
    return this.ready;
  }

  private async init() {
    const o = this.opts;
    const driver =
      o.driver ??
      (await resolveDriver(this.getApi(), {
        name: this.name,
        source: o.source ?? "auto",
        table: o.table,
        sheet: o.sheet,
        create: o.create ?? true,
      }));
    this.header = await driver.init(this.columns, { migrate: o.migrate ?? true });
    this.formulas = new Map(this.formulaFields.map((k) => [k, this.compileFormula(k, this.fields[k]!.formula!)]));
    this.driver = driver;
  }

  /**
   * `{column}` -> `{{col:N}}` (N = header position). `{id}` is the id column. Braces that do not hold a
   * name, such as the array literal `{1;2}`, are left alone; an unknown name is a SCHEMA error.
   */
  private compileFormula(key: string, formula: string): string {
    return formula.replace(/\{([A-Za-z_][\w ]*)\}/g, (_whole, name: string) => {
      const col = name === "id" ? this.idColumn : name;
      const i = this.header.indexOf(col);
      if (i < 0) {
        throw new GSheetError("SCHEMA", `[${this.name}] "${key}": formula refers to {${name}}, which is not a column`);
      }
      return `{{col:${i}}}`;
    });
  }

  /* ------------------------------ mapping ------------------------------ */

  /** Property name of a column: the id column is exposed as `id`. */
  private prop(col: string): string {
    return col === this.idColumn ? "id" : col;
  }

  private typeOf(col: string): FieldType {
    return this.types.get(col) ?? "string";
  }

  private toRow(raw: unknown[]): Row<S> {
    const row: Rec = {};
    for (const k of this.computedFields) row[k] = null; // a computed column may be missing from the sheet
    this.header.forEach((col, i) => {
      if (this.managed.has(col)) row[this.prop(col)] = deserialize(raw[i], this.typeOf(col));
    });
    return row as Row<S>;
  }

  /** A whole new row. Columns the model does not write are left empty. */
  private toCells(rec: Rec): Cell[] {
    const driver = this.driver!;
    return this.header.map((col) =>
      this.writable.has(col) ? serialize(rec[this.prop(col)], this.typeOf(col), driver.dateFormat) : null,
    );
  }

  /**
   * Only the cells of `keys` (property names). Every other cell is `undefined`, which the drivers
   * leave untouched, so formulas and columns the model does not own are never overwritten.
   */
  private toPatch(rec: Rec, keys: Set<string>): (Cell | undefined)[] {
    const driver = this.driver!;
    return this.header.map((col) =>
      this.writable.has(col) && keys.has(this.prop(col))
        ? serialize(rec[this.prop(col)], this.typeOf(col), driver.dateFormat)
        : undefined,
    );
  }

  private async load(fresh = false): Promise<Loaded<S>[]> {
    await this.sync();
    const ttl = this.opts.cache ? this.opts.cache.ttlMs : 0;
    if (!fresh && ttl && this.cache && Date.now() - this.cache.at < ttl) return this.cache.rows;

    // A row counts when a cell outside the computed / formula columns has a value. Formulas alone do
    // not make a row: a cleared formula row (or one whose formulas show "0") is not data, and must not
    // be given an id.
    const counts = this.header.map((col) => !this.fields[col]?.computed);
    // rows fetched ahead count as fresh: they were read just now, for this read, and any write has forgotten them
    const primed = this.primed && this.primed.until > Date.now() ? this.primed.raw : undefined;
    this.primed = undefined;
    const rows = (primed ?? (await this.driver!.read()))
      .filter((r) => r.values.some((v, i) => counts[i] !== false && v !== "" && v != null && v !== false))
      .map((r) => ({ rowNum: r.rowNum, row: this.toRow(r.values) }));

    // rows typed in by hand in Sheets have no id yet: assign one so they can be updated/deleted
    if (this.opts.healIds ?? this.idColumn === "id") {
      const orphans = rows.filter((r) => !r.row.id);
      if (orphans.length) {
        const now = new Date();
        const updates = orphans.map((o) => {
          const r = o.row as Rec;
          const keys = new Set(["id"]);
          r.id = this.newId();
          for (const k of this.autoFields) {
            if (r[k] == null) {
              r[k] = now;
              keys.add(k);
            }
          }
          // only the id and the empty timestamps are written: the rest of the hand-typed row stays as it is
          return { rowNum: o.rowNum, values: this.toPatch(r, keys) };
        });
        await this.driver!.update(updates);
      }
    }

    this.cache = ttl ? { at: Date.now(), rows } : undefined;
    return rows;
  }

  private invalidate() {
    this.cache = undefined;
    this.primed = undefined;
  }

  /**
   * For `db.readMany`: connects, and says which range this model would read, with a function that takes the fetched values. Null
   * when there is nothing to fetch (the model's cache is fresh, the driver cannot plan a read, or the Table is empty).
   * @internal
   */
  async prefetch(maxAgeMs: number): Promise<{ api: SheetsApiLike; range: string; take: (values: unknown[][]) => void } | null> {
    await this.sync();
    const ttl = this.opts.cache ? this.opts.cache.ttlMs : 0;
    if (ttl && this.cache && Date.now() - this.cache.at < ttl) return null;
    const plan = await this.driver!.readPlan?.();
    if (!plan) return null;
    const take = (values: unknown[][]) => {
      this.primed = { raw: plan.rows(values), until: Date.now() + maxAgeMs };
    };
    if (plan.range === null) {
      take([]);
      return null;
    }
    return { api: this.getApi(), range: plan.range, take };
  }

  /* ------------------------------ validation ------------------------------ */

  private normalize(key: string, def: FieldDef, v: unknown): unknown {
    if (v === null || v === undefined) return null;
    const bad = (what: string) => new GSheetError("VALIDATION", `[${this.name}] "${key}" must be ${what}`);
    switch (def.type) {
      case "string":
        if (typeof v !== "string") throw bad("a string");
        if (def.enum && !def.enum.includes(v)) throw bad(`one of: ${def.enum.join(", ")}`);
        return v;
      case "number":
        if (typeof v !== "number" || !Number.isFinite(v)) throw bad("a finite number");
        return v;
      case "boolean":
        if (typeof v !== "boolean") throw bad("a boolean");
        return v;
      case "date": {
        const d = v instanceof Date ? v : new Date(v as string);
        if (Number.isNaN(d.getTime())) throw bad("a valid date");
        return d;
      }
      case "json":
        try {
          JSON.stringify(v);
        } catch {
          throw bad("JSON-serializable");
        }
        return v;
    }
  }

  private requireValue(key: string, def: FieldDef, v: unknown) {
    if (def.required && (v === null || v === undefined || v === "")) {
      throw new GSheetError("VALIDATION", `[${this.name}] "${key}" is required`);
    }
  }

  private assertKnown(input: Rec, allowId: boolean) {
    for (const k of Object.keys(input)) {
      if (!(k in this.fields) && !(allowId && k === "id")) {
        throw new GSheetError("VALIDATION", `[${this.name}] unknown field "${k}"`);
      }
      if (this.fields[k]?.computed && input[k] !== undefined) {
        throw new GSheetError("VALIDATION", `[${this.name}] "${k}" is computed by the sheet and cannot be written`);
      }
    }
  }

  /**
   * `inserting`: every record is a new row, so any existing row (or an earlier record of the batch)
   * with the same value is a conflict, even with the same id. Otherwise a record may keep its own value.
   */
  private assertUnique(records: Rec[], existing: Loaded<S>[], inserting: boolean, only?: string[]) {
    const keys = only ?? ["id", ...Object.keys(this.fields).filter((k) => this.fields[k]!.unique)];
    for (const key of keys) {
      const owners = new Map<unknown, unknown>(
        existing.map((e) => [norm((e.row as Rec)[key]), inserting ? e : e.row.id]),
      );
      for (const rec of records) {
        const v = norm(rec[key]);
        if (v == null) continue;
        const owner = owners.get(v);
        const self = inserting ? rec : rec.id;
        if (owner !== undefined && owner !== self) {
          throw new GSheetError("UNIQUE", `[${this.name}] "${key}" must be unique (duplicate: ${String(v)})`);
        }
        owners.set(v, self);
      }
    }
  }

  /* ------------------------------ read ------------------------------ */

  async findMany(opts: FindOptions<Row<S>> = {}): Promise<Row<S>[]> {
    const rows = (await this.load(opts.fresh)).map((l) => l.row).filter((r) => matches(r, opts.where));
    const sorted = sortRows(rows, opts.orderBy);
    const start = opts.offset ?? 0;
    const end = opts.limit != null ? start + opts.limit : undefined;
    return sorted.slice(start, end).map((r) => ({ ...r }));
  }

  async findFirst(where?: Where<Row<S>>): Promise<Row<S> | null> {
    return (await this.findMany({ where, limit: 1 }))[0] ?? null;
  }

  findById(id: string): Promise<Row<S> | null> {
    return this.findFirst({ id } as Where<Row<S>>);
  }

  async count(where?: Where<Row<S>>): Promise<number> {
    return (await this.load()).filter((l) => matches(l.row, where)).length;
  }

  /* ------------------------------ create ------------------------------ */

  async create(data: CreateInput<S>): Promise<Row<S>> {
    return (await this.createMany([data]))[0]!;
  }

  async createMany(items: CreateInput<S>[]): Promise<Row<S>[]> {
    return this.insert(items);
  }

  /**
   * Same as `createMany`. Given ids and values (including `auto` date fields) are kept as they are,
   * which is what you want when moving or back-filling rows, for example when splitting a table into shards.
   */
  async importMany(rows: CreateInput<S>[]): Promise<Row<S>[]> {
    return this.insert(rows);
  }

  private async insert(items: CreateInput<S>[]): Promise<Row<S>[]> {
    if (!items.length) return [];
    await this.sync();
    const now = new Date();

    const records = items.map((item) => {
      const input = item as Rec;
      this.assertKnown(input, true);
      const rec: Rec = {};
      for (const [key, def] of Object.entries(this.fields)) {
        if (def.computed) {
          rec[key] = null; // the sheet fills it later; it is never written
          continue;
        }
        let v = input[key];
        if (v === undefined && def.auto) v = now;
        else if (v === undefined && def.default !== undefined) {
          v = typeof def.default === "function" ? (def.default as () => unknown)() : def.default;
        }
        rec[key] = this.normalize(key, def, v);
        this.requireValue(key, def, rec[key]);
      }
      rec.id = (input.id as string | undefined) ?? this.newId();
      return rec;
    });

    this.assertUnique(records, await this.load(true), true);
    await this.driver!.append(records.map((r) => this.toCells(r)));
    this.invalidate();
    if (this.formulas.size) await this.writeFormulas(records.map((r) => r.id as string));
    return records as unknown as Row<S>[];
  }

  /**
   * Writes the formula cells of the rows just added. Google may place appended rows in an empty row
   * of the table, so the row numbers are read back by id first instead of being guessed.
   */
  private async writeFormulas(ids: string[]) {
    const wanted = new Set(ids);
    const rows = (await this.load(true)).filter((l) => wanted.has(l.row.id));
    const index = new Map(this.header.map((c, i) => [c, i]));
    await this.driver!.update(
      rows.map((l) => {
        const values: (Cell | undefined)[] = this.header.map(() => undefined);
        for (const [key, template] of this.formulas) {
          const i = index.get(key);
          if (i !== undefined) values[i] = { formula: template };
        }
        return { rowNum: l.rowNum, values };
      }),
    );
    this.invalidate();
  }

  /* ------------------------------ update ------------------------------ */

  async update(where: Where<Row<S>>, data: UpdateInput<S>): Promise<Row<S>[]> {
    const patch = data as Rec;
    this.assertKnown(patch, false);

    const all = await this.load(true);
    const targets = all.filter((l) => matches(l.row, where));
    if (!targets.length) return [];
    return this.applyUpdate(all, targets, patch);
  }

  private applyUpdate(all: Loaded<S>[], targets: Loaded<S>[], patch: Rec): Promise<Row<S>[]> {
    return this.applyPatches(all, targets.map((target) => ({ target, patch })));
  }

  /** Each target row gets its own patch, in one write. A given `auto` date wins over "now". */
  private async applyPatches(all: Loaded<S>[], items: { target: Loaded<S>; patch: Rec }[]): Promise<Row<S>[]> {
    const now = new Date();
    const touched = new Set<string>();
    const next = items.map(({ target, patch }) => {
      const clean: Rec = {};
      for (const [key, v] of Object.entries(patch)) {
        if (v === undefined) continue;
        const def = this.fields[key]!;
        clean[key] = this.normalize(key, def, v);
        this.requireValue(key, def, clean[key]);
        touched.add(key);
      }
      const keys = new Set(Object.keys(clean));
      const rec: Rec = { ...(target.row as Rec), ...clean };
      for (const k of this.autoFields) {
        if (this.fields[k]!.auto !== "update") continue;
        keys.add(k);
        if (!(k in clean)) rec[k] = now;
      }
      return { rowNum: target.rowNum, rec, keys };
    });

    const touchedUnique = [...touched].filter((k) => this.fields[k]!.unique);
    if (touchedUnique.length) this.assertUnique(next.map((n) => n.rec), all, false, touchedUnique);

    // partial write: only the changed fields and the "update" timestamps
    await this.driver!.update(next.map((n) => ({ rowNum: n.rowNum, values: this.toPatch(n.rec, n.keys) })));
    this.invalidate();
    return next.map((n) => n.rec as unknown as Row<S>);
  }

  /**
   * Writes many rows by id after one read: a row whose id is in the sheet gets the fields given (its
   * other cells stay as they are), a new id is added as a row. Values given for `auto` dates are kept,
   * so copying rows from another store keeps their timestamps. Returns the rows in the order given.
   */
  async saveMany(rows: SaveInput<S>[]): Promise<Row<S>[]> {
    return (await this.saveSplit(rows)).rows;
  }

  /** `saveMany`, also telling which ids were added. Used by sharded models to move rows. @internal */
  async saveSplit(rows: SaveInput<S>[]): Promise<{ rows: Row<S>[]; created: Set<string> }> {
    if (!rows.length) return { rows: [], created: new Set() };
    await this.sync();
    const seen = new Set<string>();
    for (const input of rows as Rec[]) {
      this.assertKnown(input, true);
      this.requireId(input.id);
      if (seen.has(input.id as string)) {
        throw new GSheetError("VALIDATION", `[${this.name}] id "${String(input.id)}" appears twice in saveMany`);
      }
      seen.add(input.id as string);
    }

    const all = await this.load(true);
    const byId = new Map(all.map((l) => [l.row.id, l]));
    const updates: { target: Loaded<S>; patch: Rec }[] = [];
    const inserts: Rec[] = [];
    for (const input of rows as Rec[]) {
      const target = byId.get(input.id as string);
      if (!target) {
        inserts.push(input);
        continue;
      }
      const { id: _id, ...patch } = input;
      updates.push({ target, patch });
    }

    const out = new Map<string, Row<S>>();
    if (updates.length) for (const row of await this.applyPatches(all, updates)) out.set(row.id, row);
    if (inserts.length) for (const row of await this.insert(inserts as CreateInput<S>[])) out.set(row.id, row);
    return {
      rows: (rows as Rec[]).map((input) => out.get(input.id as string)!),
      created: new Set(inserts.map((input) => input.id as string)),
    };
  }

  private requireId(id: unknown) {
    if (id === null || id === undefined || id === "") {
      throw new GSheetError("VALIDATION", `[${this.name}] an id is required`);
    }
  }

  async updateById(id: string, data: UpdateInput<S>): Promise<Row<S> | null> {
    this.requireId(id);
    return (await this.update({ id } as Where<Row<S>>, data))[0] ?? null;
  }

  /** Updates the first match, or creates a new row when nothing matches. */
  async upsert(where: Where<Row<S>>, data: CreateInput<S>): Promise<Row<S>> {
    const all = await this.load(true);
    const found = all.find((l) => matches(l.row, where));
    if (found) {
      const { id: _ignored, ...rest } = data as Rec;
      this.assertKnown(rest, false);
      return (await this.applyUpdate(all, [found], rest))[0]!;
    }
    return this.create(data);
  }

  /* ------------------------------ delete ------------------------------ */

  /** Deletes all matching rows and returns how many were removed. */
  async delete(where: Where<Row<S>>): Promise<number> {
    const targets = (await this.load(true)).filter((l) => matches(l.row, where));
    if (!targets.length) return 0;
    await this.driver!.remove(targets.map((t) => t.rowNum));
    this.invalidate();
    return targets.length;
  }

  async deleteById(id: string): Promise<boolean> {
    this.requireId(id);
    return (await this.delete({ id } as Where<Row<S>>)) > 0;
  }

  /* ------------------------------ join ------------------------------ */

  /** Joins this model with another one (also across spreadsheets). See `join`. */
  join<R extends object, As extends string, Many extends boolean = false, T extends JoinType = "left">(
    other: Queryable<R>,
    opts: JoinOptions<Row<S>, R, As, Many, T>,
  ): Promise<Joined<Row<S>, R, As, Many, T>[]> {
    return join<Row<S>, R, As, Many, T>(this as unknown as Queryable<Row<S>>, other, opts);
  }
}
