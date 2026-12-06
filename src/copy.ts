import { colLetter, quoteSheet } from "./a1.js";
import type { SheetsApi } from "./client.js";
import { GSheetError } from "./errors.js";

export interface CopySheetsOptions {
  /** Spreadsheet to copy from. */
  from: string;
  /** Spreadsheet to copy into. Default: the GSheetDB's default spreadsheet. */
  to?: string;
  /**
   * Tabs to copy: a title, or `{ sheet, title }` to give the copy another name. They are copied
   * together, so formulas, charts and pivot tables that point from one to another keep working.
   */
  sheets: (string | { sheet: string; title?: string })[];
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
  pivot?: (pivotTable: any, at: { sheet: string; row: number; column: number }) => any | null;
  /**
   * Rewrites a chart that reads another tab before it is rebuilt, for example to point a series at other
   * columns. Gets `{ spec, position }` with sheet ids already mapped, and `at.title(sheetId)`, the title
   * of a destination tab. Return null to leave the chart as Google copied it.
   */
  chart?: (chart: any, at: { sheet: string; title: (sheetId: number) => string | undefined }) => any | null;
  /** Replace a tab with the same title in the destination. Default false: such a tab is an error. */
  overwrite?: boolean;
}

export interface CopySheetsResult {
  sheets: { title: string; sheetId: number }[];
  /** Formula cells written. */
  formulas: number;
  /** Charts that could not be added, with Google's reason. */
  skippedCharts: { sheet: string; reason: string }[];
}

const apply = (formula: string, replace: CopySheetsOptions["replace"]) =>
  (replace ?? []).reduce((f, [find, to]) => (typeof find === "string" ? f.split(find).join(to) : f.replace(find, to)), formula);

const GRID_KEYS = ["sheetId", "rowIndex", "columnIndex", "startRowIndex", "endRowIndex", "startColumnIndex", "endColumnIndex"];
/** A range or cell in a chart or pivot definition. Google leaves `sheetId` out when it is 0. */
const sheetOf = (o: Record<string, unknown>): number | null =>
  GRID_KEYS.some((k) => k in o) ? (typeof o.sheetId === "number" ? o.sheetId : 0) : null;

/** Every sheet reference in a chart or pivot definition, mapped where the map knows it. */
function remapIds<T>(value: T, ids: Map<number, number>): T {
  if (Array.isArray(value)) return value.map((v) => remapIds(v, ids)) as T;
  if (value && typeof value === "object") {
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(value)) out[k] = remapIds(v, ids);
    const id = sheetOf(out);
    if (id !== null && ids.has(id)) out.sheetId = ids.get(id);
    return out as T;
  }
  return value;
}

/**
 * Copies tabs between spreadsheets with copyTo, then repairs what copyTo breaks: Google turns every
 * reference to a tab or Table that is not part of the copy into `#REF!`, so each formula is written again
 * from the source text (after `replace`), and charts and pivot tables are rebuilt with their sheet ids mapped.
 */
export async function copySheets(src: SheetsApi, dst: SheetsApi, opts: CopySheetsOptions): Promise<CopySheetsResult> {
  const wanted = opts.sheets.map((s) => (typeof s === "string" ? { sheet: s, title: s } : { sheet: s.sheet, title: s.title ?? s.sheet }));
  const [srcSheets, dstSheets] = await Promise.all([src.listSheets(), dst.listSheets()]);

  const ids = new Map<number, number>();
  const clashes = dstSheets.filter((d) => wanted.some((w) => w.title === d.title));
  if (clashes.length && !opts.overwrite) {
    throw new GSheetError("SCHEMA", `The destination already has ${clashes.map((c) => `"${c.title}"`).join(", ")}. Pass overwrite: true to replace.`);
  }
  for (const [from, to] of Object.entries(opts.sheetMap ?? {})) {
    const s = srcSheets.find((x) => x.title === from);
    const d = dstSheets.find((x) => x.title === to);
    if (!s) throw new GSheetError("SCHEMA", `sheetMap: the source has no tab "${from}"`);
    if (!d) throw new GSheetError("SCHEMA", `sheetMap: the destination has no tab "${to}"`);
    ids.set(s.sheetId, d.sheetId);
  }

  // 1. copy, then give each copy its title (after removing a tab it replaces)
  const copies: { sheet: string; title: string; srcId: number; sheetId: number; details: Awaited<ReturnType<SheetsApi["sheetDetails"]>> }[] = [];
  for (const w of wanted) {
    const s = srcSheets.find((x) => x.title === w.sheet);
    if (!s) throw new GSheetError("SCHEMA", `The source has no tab "${w.sheet}"`);
    const copied = await src.copySheetTo(s.sheetId, dst.spreadsheetId);
    ids.set(s.sheetId, copied.sheetId);
    copies.push({ sheet: w.sheet, title: w.title, srcId: s.sheetId, sheetId: copied.sheetId, details: await src.sheetDetails(w.sheet) });
  }
  await dst.batchUpdate([
    ...clashes.map((c) => ({ deleteSheet: { sheetId: c.sheetId } })),
    ...copies.map((c) => ({
      updateSheetProperties: {
        properties: { sheetId: c.sheetId, title: c.title, hidden: Boolean(c.details.properties.hidden) },
        fields: "title,hidden",
      },
    })),
  ]);

  // Google names a copied Table "<name>_2" while a Table of that name exists, which is the case for the tab
  // it replaces: once that tab is gone, each copied Table gets its source name back, so formulas find it.
  const after = await dst.listSheets();
  const taken = new Set(after.flatMap((s) => s.tables.map((t) => t.name)));
  const names = copies.flatMap((c) => {
    const source = srcSheets.find((s) => s.sheetId === c.srcId)?.tables ?? [];
    const copied = after.find((s) => s.sheetId === c.sheetId)?.tables ?? [];
    return copied.flatMap((t) => {
      const name = source.find(
        (s) => s.range.startRowIndex === t.range.startRowIndex && s.range.startColumnIndex === t.range.startColumnIndex,
      )?.name;
      if (!name || name === t.name || taken.has(name)) return [];
      taken.add(name);
      return [{ updateTable: { table: { tableId: t.tableId, name }, fields: "name" } }];
    });
  });
  if (names.length) await dst.batchUpdate(names);

  // 2. formulas, from the source text; a renamed tab is renamed in them too
  const renames: [string, string][] = copies
    .filter((c) => c.title !== c.sheet)
    .flatMap((c) => [[`${quoteSheet(c.sheet)}!`, `${quoteSheet(c.title)}!`], [`${c.sheet}!`, `${quoteSheet(c.title)}!`]] as [string, string][]);
  let formulas = 0;
  for (const c of copies) {
    const grid = await src.getFormulas(quoteSheet(c.sheet));
    const data: { range: string; values: unknown[][] }[] = [];
    grid.forEach((row, i) => {
      let run: { start: number; cells: string[] } | null = null;
      const flush = () => {
        if (!run) return;
        const a = `${colLetter(run.start + 1)}${i + 1}`;
        const b = `${colLetter(run.start + run.cells.length)}${i + 1}`;
        data.push({ range: `${quoteSheet(c.title)}!${a}:${b}`, values: [run.cells] });
        formulas += run.cells.length;
        run = null;
      };
      row.forEach((cell, j) => {
        if (typeof cell === "string" && cell.startsWith("=")) {
          const f = apply(apply(cell, renames), opts.replace);
          if (run && run.start + run.cells.length === j) run.cells.push(f);
          else {
            flush();
            run = { start: j, cells: [f] };
          }
        } else flush();
      });
      flush();
    });
    if (data.length) await dst.batchUpdateValues(data, "USER_ENTERED");
  }

  // 3. pivot tables, with sheet ids mapped and the caller's rewrite
  for (const c of copies) {
    for (const p of c.details.pivots) {
      const mapped = remapIds(p.pivotTable, ids);
      const next = opts.pivot ? opts.pivot(mapped, { sheet: c.sheet, row: p.row, column: p.column }) : mapped;
      await dst.batchUpdate([
        {
          updateCells: {
            start: { sheetId: c.sheetId, rowIndex: p.row, columnIndex: p.column },
            rows: [{ values: [next ? { pivotTable: next } : {}] }],
            fields: "pivotTable",
          },
        },
      ]);
    }
  }

  // 4. charts that read another tab: copyTo keeps them but loses that range, so each is rebuilt from the
  //    source with sheet ids mapped. The copy of a chart sits where the source chart sits, which pairs them.
  const skippedCharts: CopySheetsResult["skippedCharts"] = [];
  const now = await dst.listSheetCharts();
  const titles = new Map<number, string>(dstSheets.map((d) => [d.sheetId, d.title]));
  for (const c of copies) titles.set(c.sheetId, c.title);
  for (const c of copies) {
    const copied = now.get(c.sheetId) ?? [];
    for (const chart of c.details.charts) {
      const { chartId: _id, position, ...rest } = chart;
      if (!readsOtherSheets(rest, c.srcId)) continue;
      const twin = copied.find((x) => samePlace(x.position, position));
      try {
        if (!rest.spec || !Object.keys(rest.spec).length) throw new Error("Google does not describe this chart type, so it cannot be rebuilt");
        const mapped = remapIds({ ...rest, position }, ids);
        const next = opts.chart ? opts.chart(mapped, { sheet: c.sheet, title: (id) => titles.get(id) }) : mapped;
        if (!next) continue;
        await dst.batchUpdate([
          ...(twin ? [{ deleteEmbeddedObject: { objectId: twin.chartId } }] : []),
          { addChart: { chart: addable(next) } },
        ]);
      } catch (e) {
        skippedCharts.push({ sheet: c.title, reason: e instanceof Error ? e.message : String(e) });
      }
    }
  }

  return { sheets: copies.map((c) => ({ title: c.title, sheetId: c.sheetId })), formulas, skippedCharts };
}

/** Google returns `lineSmoothing` on any basic chart, but refuses it on add unless the chart draws lines. */
const SMOOTH = new Set(["LINE", "COMBO", "SCATTER"]);
function addable(chart: any): any {
  const basic = chart?.spec?.basicChart;
  if (!basic || !("lineSmoothing" in basic) || SMOOTH.has(basic.chartType)) return chart;
  const { lineSmoothing: _drop, ...rest } = basic;
  return { ...chart, spec: { ...chart.spec, basicChart: rest } };
}

/** True when a chart reads a range on a tab other than its own. */
function readsOtherSheets(chart: unknown, own: number): boolean {
  let found = false;
  const walk = (v: unknown) => {
    if (found || !v || typeof v !== "object") return;
    if (Array.isArray(v)) return v.forEach(walk);
    const id = sheetOf(v as Record<string, unknown>);
    if (id !== null && id !== own) found = true;
    else Object.values(v).forEach(walk);
  };
  walk(chart);
  return found;
}

const samePlace = (a: any, b: any) => {
  const p = a?.overlayPosition;
  const q = b?.overlayPosition;
  return Boolean(p && q) && p.anchorCell?.rowIndex === q.anchorCell?.rowIndex && p.anchorCell?.columnIndex === q.anchorCell?.columnIndex &&
    (p.offsetXPixels ?? 0) === (q.offsetXPixels ?? 0) && (p.offsetYPixels ?? 0) === (q.offsetYPixels ?? 0);
};
