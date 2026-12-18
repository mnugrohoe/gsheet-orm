import { SheetsApi, lazySheets, type ClientOptions, type SheetsApiLike } from "./client.js";
import { copySheets, type CopySheetsOptions, type CopySheetsResult } from "./copy.js";
import { GSheetError } from "./errors.js";
import { Model } from "./model.js";
import {
  ShardedModel,
  type PartitionedModelOptions,
  type ShardDef,
  type ShardedOptions,
} from "./sharded.js";
import type { ModelOptions, Schema } from "./types.js";

export interface GSheetDBOptions extends ClientOptions {
  /**
   * Spreadsheets this database is split over, by range (for example one per year).
   * Models opt in with `db.model(name, schema, { partitionBy: "field" })`.
   * Models without `partitionBy` keep using `spreadsheetId`.
   */
  shards?: ShardDef[];
  /** Max spreadsheets queried in parallel by sharded models. Default 4. */
  concurrency?: number;
}

export class GSheetDB {
  private readonly apis = new Map<string, SheetsApi>();
  private readonly getSheets;

  constructor(private readonly opts: GSheetDBOptions = {}) {
    this.getSheets = lazySheets(opts);
  }

  /** API handle for one spreadsheet. All spreadsheets share a single Google login. */
  apiFor(spreadsheetId: string): SheetsApi {
    let api = this.apis.get(spreadsheetId);
    if (!api) {
      api = new SheetsApi({ ...this.opts, spreadsheetId }, this.getSheets);
      this.apis.set(spreadsheetId, api);
    }
    return api;
  }

  /** API handle for the default spreadsheet. */
  get api(): SheetsApi {
    if (!this.opts.spreadsheetId) {
      throw new GSheetError(
        "CONFIG",
        "No default spreadsheetId. Pass one to GSheetDB or to the model.",
      );
    }
    return this.apiFor(this.opts.spreadsheetId);
  }

  /**
   * Define a model. It has the same methods whether or not it is sharded.
   *
   * - Without `partitionBy`: one spreadsheet (`options.spreadsheetId`, else the default one).
   *   It binds to a Sheets Table named `name`, falls back to a tab named `name`, and creates a
   *   Table when neither exists.
   * - With `partitionBy`: rows are split over the shards declared on `GSheetDB`
   *   (or on this model) by that date or number field, and routed automatically.
   */
  model<const S extends Schema>(
    name: string,
    schema: S,
    opts: PartitionedModelOptions,
  ): ShardedModel<S>;
  model<const S extends Schema>(
    name: string,
    schema: S,
    opts?: ModelOptions,
  ): Model<S>;
  model<const S extends Schema>(
    name: string,
    schema: S,
    opts: ModelOptions | PartitionedModelOptions = {},
  ): Model<S> | ShardedModel<S> {
    if ("partitionBy" in opts && opts.partitionBy) {
      if ((opts as ModelOptions).spreadsheetId) {
        throw new GSheetError(
          "CONFIG",
          `[${name}] "spreadsheetId" cannot be combined with "partitionBy"`,
        );
      }
      const shards = opts.shards ?? this.opts.shards;
      if (!shards?.length) {
        throw new GSheetError(
          "CONFIG",
          `[${name}] "partitionBy" needs shards: pass \`shards\` to GSheetDB (or to this model)`,
        );
      }
      return this.sharded(name, schema, {
        ...opts,
        shards,
        concurrency: opts.concurrency ?? this.opts.concurrency,
      });
    }

    const id = (opts as ModelOptions).spreadsheetId ?? this.opts.spreadsheetId;
    return new Model<S>(name, schema, opts as ModelOptions, () => {
      if (!id)
        throw new GSheetError(
          "CONFIG",
          `[${name}] no spreadsheetId. Pass one to GSheetDB or to the model.`,
        );
      return this.apiFor(id);
    });
  }

  /**
   * Reads many models ahead in as few requests as it can: the ranges of the models in one spreadsheet go out in one
   * `values.batchGet`, and each model keeps its rows for its next read (once, and only for `maxAgeMs`, 5 s by default).
   * A page that needs ten models spends one read request on their rows instead of ten. Sharded models read as usual
   * (their rows sit in several spreadsheets); a model with a fresh `cache` is left alone. Nothing changes for the
   * code that reads afterwards: `findMany` and the rest work the same, they just find the rows ready.
   */
  async readMany(models: (Model<any> | ShardedModel<any>)[], opts: { maxAgeMs?: number } = {}): Promise<void> {
    const maxAge = opts.maxAgeMs ?? 5000;
    const plans = (await Promise.all(models.map((m) => (m instanceof Model ? m.prefetch(maxAge) : null)))).filter((p): p is NonNullable<typeof p> => p !== null);
    const byApi = new Map<SheetsApiLike, typeof plans>();
    for (const plan of plans) byApi.set(plan.api, [...(byApi.get(plan.api) ?? []), plan]);
    await Promise.all(
      [...byApi].map(async ([api, group]) => {
        // the API takes many ranges; 100 at a time keeps the request line short
        for (let i = 0; i < group.length; i += 100) {
          const part = group.slice(i, i + 100);
          const values = api.batchGetValues ? await api.batchGetValues(part.map((p) => p.range)) : await Promise.all(part.map((p) => api.getValues(p.range)));
          part.forEach((p, j) => p.take(values[j] ?? []));
        }
      }),
    );
  }

  /**
   * Copies tabs from another spreadsheet (a report, a dashboard) into this one, with formats, charts and
   * pivot tables, and repairs the references copyTo breaks. See `CopySheetsOptions`.
   */
  copySheets(opts: CopySheetsOptions): Promise<CopySheetsResult> {
    const to = opts.to ?? this.opts.spreadsheetId;
    if (!to) throw new GSheetError("CONFIG", "copySheets: no destination. Pass `to` or a default spreadsheetId.");
    return copySheets(this.apiFor(opts.from), this.apiFor(to), opts);
  }

  /**
   * Same as `db.model(name, schema, { partitionBy, shards })`, always with the shards given here.
   * Use it when this model has its own shard list.
   */
  sharded<const S extends Schema>(
    name: string,
    schema: S,
    opts: ShardedOptions,
  ): ShardedModel<S> {
    return new ShardedModel<S>(name, schema, opts, (id) => this.apiFor(id));
  }
}
