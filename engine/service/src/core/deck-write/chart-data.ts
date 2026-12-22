// chart_data: a chart's series set, added or taken out and its categories given again, written to its embedded
// workbook through the workbook core and to the chart part's references and caches, so PowerPoint and LibreOffice
// draw the same points as the workbook holds. A chart whose data is a workbook outside the file that the application
// reloads is refused; one with no workbook, or a linked one it does not reload, is edited in its caches, which is
// all a viewer reads. Series given in place each keep their look under another name, as a chart led on by a month does. A first value below zero moves the categories' names to the low end, as a new chart's are. A numberFormat sets the caches', the value axis's and the format of the labels that draw values.
import type { ChartKeptWhy, RefusalReason } from "@agentic-office/contracts";
import type { DeckChartOp, DeckChartSeriesAgain, DeckChartSeriesIn, OpId, PartName } from "@agentic-office/types";
import {
  axisFormatSplice,
  blockCells,
  blockOf,
  categoryAxis,
  categoryPoints,
  chartSource,
  dataSplices,
  onFirst,
  openEmbedded,
  paletteOf,
  placesOf,
  refsAfter,
  tickLabelsAt,
  tickLabelSplice,
  type Block,
  type ChartRead,
  type DataOut,
  type Refs,
} from "../charts/index.ts";
import { generalText } from "../sml/index.ts";
import { groundOf } from "./chart-ink.ts";
import { drawable } from "./chart-look.ts";
import { chartClash, chartOf, chartUnit } from "./chart-words.ts";
import { mismatch, pieceExpectOk, pieceLabels } from "./expect.ts";
import { wrongUnit } from "./target.ts";
import { unitAt } from "./units.ts";
import type { DeckWork } from "./work.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

type DataOp = Extract<DeckChartOp, { op: "chart_data" }>;
type Table = {
  /** null: those the chart has, which the op does not give. */
  readonly categories: readonly number[] | readonly string[] | null;
  readonly series: readonly (DeckChartSeriesIn & { readonly from: number | null })[];
};

/** The plots whose data deck.chart writes: one series of points per category. */
const DATA_PLOTS = new Set([
  "barChart",
  "bar3DChart",
  "lineChart",
  "line3DChart",
  "pieChart",
  "pie3DChart",
  "doughnutChart",
  "areaChart",
  "area3DChart",
  "radarChart",
]);
const PIES = new Set(["pieChart", "pie3DChart", "doughnutChart"]);

const kept = (anchor: DataOp["anchor"], why: ChartKeptWhy, detail: string): RefusalReason => ({
  code: "chart_not_editable",
  anchor,
  why,
  detail,
});
const invalid = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

const nameOf = (r: ChartRead, i: number): string => r.series[i]?.name?.text ?? `series ${i + 1}`;
const pointText = (v: string | number | null): string =>
  v === null ? "" : typeof v === "number" ? generalText(v) : v;

/** How many points the table draws: one for each category given, else those of its longest series. */
const countOf = (t: Table): number => t.series.reduce((n, s) => Math.max(n, s.values.length), t.categories?.length ?? 0);

/** The table with an empty point for each that a series has fewer than the longest. */
function levelled(t: Table): Table {
  const n = countOf(t);
  return { ...t, series: t.series.map((s) => ({ ...s, values: Array.from({ length: n }, (_, k) => s.values[k] ?? null) })) };
}

/** The table with its series in the order the op names them, or the refusal where that is not each of them once. */
function ordered(table: Table, order: readonly string[], at: string): Table | RefusalReason {
  const left = [...table.series];
  const series = order.flatMap((n) => {
    const i = left.findIndex((s) => s.name === n);
    return i < 0 ? [] : left.splice(i, 1);
  });
  return series.length === order.length && left.length === 0
    ? { ...table, series }
    : invalid(
        `${at}.order`,
        `it names "${order.join('", "')}"`,
        `each series once: "${table.series.map((s) => s.name).join('", "')}"`,
      );
}

/** A series' values as the op gives them, a kept point the number the chart holds it at in `keptOf`, else in `own`. */
function valuesOf(read: ChartRead, s: DeckChartSeriesAgain, own: number): (number | null)[] {
  const held = read.series[s.keptOf ?? own]?.values.points ?? [];
  return s.values.map((v, k) => {
    const point = s.kept?.[k] ?? null;
    const n = point === null ? null : held[point];
    return typeof n === "number" ? n : v;
  });
}

/** The chart's own series at their places, each under the name the op gives it, or the refusal where some are not named. */
function inPlaces(op: DataOp, read: ChartRead, categories: Table["categories"], at: string): Table | RefusalReason {
  const names = read.series.map((_, i) => nameOf(read, i));
  return op.series.length === names.length && op.remove.length === 0 && op.order === undefined
    ? levelled({
        categories,
        series: op.series.map((s, i) => {
          const same = names.indexOf(s.name);
          return { name: s.name, values: valuesOf(read, s, same < 0 ? i : same), from: i };
        }),
      })
    : invalid(
        `${at}.inPlace`,
        `${op.series.length} series for the ${names.length} of the chart, or a remove or an order beside them`,
        `each of its series once, in its order: "${names.join('", "')}"`,
      );
}

/** Where each category of `cats` stood in `was`, -1 for a new one: those of one text, as two years' Q1, each in turn. */
function placesIn(was: readonly string[], cats: readonly string[]): number[] {
  const left = new Map<string, number[]>();
  for (const [j, c] of was.entries()) left.set(c, [...(left.get(c) ?? []), j]);
  return cats.map((c) => left.get(c)?.shift() ?? -1);
}

/**
 * The chart's table after the op, or the refusal: in the op's order, else kept series in theirs, then new ones. Where
 * the op gives no categories each series the op leaves keeps its points, whatever the chart states of its categories.
 */
function tableAfter(op: DataOp, read: ChartRead, index: number): Table | RefusalReason {
  const had = read.series[0]?.categories;
  const was = (had?.points ?? []).map(pointText);
  const drawn = read.series.reduce((n, s) => Math.max(n, s.values.points.length), was.length);
  const places = op.categories === undefined ? Array.from({ length: drawn }, (_, j) => j) : placesIn(was, op.categories);
  const at = `ops[${index}]`;
  const names = read.series.map((_, i) => nameOf(read, i));
  const unknown = op.remove.filter((n) => !names.includes(n));
  if (unknown.length > 0)
    return invalid(
      `${at}.remove`,
      `no series "${unknown.join('", "')}"`,
      `one of: "${names.join('", "')}"`,
    );
  const sent = new Map(op.series.map((s) => [s.name, s]));
  for (const s of op.series)
    if (s.values.length !== places.length && (was.length > 0 || op.categories !== undefined))
      return invalid(
        `${at}.series`,
        `"${s.name}" has ${s.values.length} values for ${places.length} categories`,
        `one value per category, in order: ${(op.categories ?? was).join(", ")}`,
      );
  const points = op.categories === undefined ? null : categoryPoints(had, op.categories, read.date1904);
  if (op.inPlace === true) return inPlaces(op, read, points, at);
  const series: Table["series"][number][] = [];
  for (const [i, name] of names.entries()) {
    if (op.remove.includes(name)) continue;
    const given = sent.get(name);
    if (given !== undefined) {
      series.push({ ...given, values: valuesOf(read, given, i), from: i });
      continue;
    }
    const old = read.series[i]?.values.points ?? [];
    const fresh = places.indexOf(-1);
    if (fresh >= 0)
      return invalid(
        `${at}.series`,
        `"${name}" has no value for the new category "${op.categories?.[fresh] ?? ""}"`,
        `"${name}" in series with one value per category`,
      );
    const held = places.map((j) => old[j] ?? null);
    series.push({ name, values: held.map((v) => (typeof v === "number" ? v : null)), from: i });
  }
  for (const s of op.series) if (!names.includes(s.name)) series.push({ ...s, from: null });
  const table = levelled({ categories: points, series });
  return op.order === undefined ? table : ordered(table, op.order, at);
}

type Booked =
  | { block: Block | null; book: Parameters<typeof blockCells>[1]; to: PartName | null }
  | RefusalReason;
/** Where the data goes: the block its workbook holds, or none for a chart edited in its caches alone. */
function blockFor(
  w: DeckWork,
  op: DataOp,
  part: Parameters<typeof chartSource>[1],
  read: ChartRead,
): Booked {
  const src = chartSource(w.state.doc, part, read);
  if (src.kind === "linked" && read.autoUpdate)
    return kept(
      op.anchor,
      "linked",
      `its data is linked to ${src.target}, which PowerPoint reloads`,
    );
  const block = blockOf(read);
  if (src.kind !== "embedded")
    return { block: typeof block === "string" ? null : block, book: null, to: null };
  if (typeof block === "string") return kept(op.anchor, "layout", block);
  const book = openEmbedded(w.state.doc, src.part);
  if (typeof book === "string") return kept(op.anchor, "workbook", `its workbook: ${book}`);
  return { block, book: book.model, to: src.part };
}

type PieceUnit = NonNullable<ReturnType<typeof chartUnit>>;
interface Target {
  readonly u: PieceUnit;
  readonly part: PartName;
  readonly read: ChartRead;
  readonly pie: string | null;
}

/** The chart the op names, read, of a kind whose data deck.chart writes; else the refusal. */
function targetOf(w: DeckWork, op: DataOp): Target | RefusalReason {
  const r = unitAt(w.bound, op.anchor);
  if (!r.ok) return r.reason;
  const u = chartUnit(r.value);
  if (u === null) return wrongUnit(r.value, "a chart", null);
  if (!pieceExpectOk(w.bound, u, op.expect))
    return mismatch(w.bound, u.anchor, op.expect, pieceLabels(w.bound, u)[0] ?? "");
  const chart = chartOf(w, u);
  if (chart === null)
    return kept(op.anchor, "kind", "it is a chart type this version does not read");
  const plot = chart.read.plots[0];
  const tokens = w.plan.tokens(chart.part);
  if (chart.read.plots.length > 1 && placesOf(tokens, chart.read) === null)
    return kept(op.anchor, "plots", `it combines ${chart.read.plots.length} chart types`);
  if (plot === undefined || !DATA_PLOTS.has(plot.local))
    return kept(op.anchor, "kind", `it is a ${plot?.words ?? "chart"} chart`);
  return { u, ...chart, pie: PIES.has(plot.local) ? plot.words : null };
}

/** The read with the values of every series on the first axis in `code`, so the caches written again carry it. */
function inFormat(t: XmlTokens, read: ChartRead, code: string | undefined): ChartRead {
  if (code === undefined) return read;
  const first = onFirst(t, read);
  const set = (s: ChartRead["series"][number]) => (first.has(s.el) ? { ...s, values: { ...s.values, formatCode: code } } : s);
  return { ...read, series: read.series.map(set) };
}

/** What the chart part is written to hold: the table, with the references the block gives or the ones it had. */
function dataOut(op: DataOp, read: ChartRead, table: Table, refs: Refs | null): DataOut {
  return {
    colours: op.colours ?? "position",
    labelFormat: op.numberFormat,
    categories: table.categories,
    categoriesRef: refs?.categories ?? read.series[0]?.categories.ref ?? null,
    series: table.series.map((s, i) => {
      const was = s.from === null ? undefined : read.series[s.from];
      return {
        from: s.from,
        name: s.name,
        nameRef: refs?.series[i]?.name ?? was?.name?.ref ?? null,
        values: s.values,
        format: s.format,
        valuesRef: refs?.series[i]?.values ?? was?.values.ref ?? null,
      };
    }),
  };
}

/** The table into the chart's workbook, when the op changes its data and the chart has one. */
function writeBook(
  w: DeckWork,
  op: DataOp,
  at: Exclude<Booked, RefusalReason>,
  table: Table,
): void {
  const same = op.series.length === 0 && op.remove.length === 0 && op.categories === undefined;
  if (same && op.order === undefined) return;
  if (at.block === null || at.to === null) return;
  const cells = blockCells(at.block, at.book, table.categories, table.series);
  w.chartBook(at.to, op.anchor, cells.cells, cells.moves);
}

type Points = readonly (string | number | null)[];
const goesBelow = (values: readonly Points[]): boolean =>
  values.some((v) => v.some((x) => typeof x === "number" && x < 0));

/** The categories' names put at the low end where a value first goes below zero: at the axis a bar runs over them. */
function namesClear(tokens: XmlTokens, read: ChartRead, table: Table): XmlSplice[] {
  const axis = categoryAxis(read);
  const first = goesBelow(table.series.map((s) => s.values)) && !goesBelow(read.series.map((s) => s.values.points));
  return axis !== undefined && first && tickLabelsAt(tokens, axis.el) === "nextTo"
    ? [tickLabelSplice(tokens, axis.el, "low")]
    : [];
}

export function planChartData(
  w: DeckWork,
  op: DataOp,
  index: number,
  id: OpId,
): RefusalReason | null {
  const t = targetOf(w, op);
  if ("code" in t) return t;
  const { u, part, read } = t;
  const fmt = op.numberFormat;
  if (fmt !== undefined && !drawable(fmt))
    return invalid(
      `ops[${index}].numberFormat`,
      `"${fmt}"`,
      'an Excel code: "#,##0", "$#,##0" or "0.0%"',
    );
  const table = tableAfter(op, read, index);
  if ("code" in table) return table;
  if (t.pie !== null && table.series.length > 1)
    return kept(
      op.anchor,
      "pie",
      `a ${t.pie} chart draws one series, and this would give it ${table.series.length}`,
    );
  const at = blockFor(w, op, part, read);
  if ("code" in at) return at;
  const refs =
    at.block === null ? null : refsAfter(at.block, countOf(table) || at.block.count, table.series.length);
  const tokens = w.plan.tokens(part);
  const odd = op.series.find((s) => s.format !== undefined && !drawable(s.format));
  if (odd !== undefined) return invalid(`ops[${index}].series`, `"${odd.format ?? ""}"`, 'an Excel code: "0%" or "0.0%"');
  const palette = paletteOf(w.state.doc, part, tokens);
  const splices = dataSplices(tokens, inFormat(tokens, read, fmt), dataOut(op, read, table, refs), palette, groundOf(w, u.slide));
  if (typeof splices === "string") return kept(op.anchor, "plots", splices);
  const clash = chartClash(w, part, "data", index, op.anchor);
  if (clash !== null) return clash;
  writeBook(w, op, at, table);
  for (const s of [...splices, ...namesClear(tokens, read, table)]) w.plan.splice(part, s);
  const axis = read.axes.find((a) => a.kind === "value");
  if (fmt !== undefined && axis !== undefined)
    w.plan.splice(part, axisFormatSplice(tokens, axis.el, fmt));
  w.declare({ op: id, anchor: u.anchor, kind: u.kind, text: null, box: null });
  return null;
}
