// A chart piece as a reader sees it: its type, title, axis titles, legend, categories and each series' values as
// the chart draws them, read from the chart part's caches through core/charts, and whether those points are what
// its embedded workbook holds. Capped at CHART_POINTS points and CHART_SERIES series, the cap said.
import {
  CHART_POINTS,
  CHART_SERIES,
  type ChartDataView,
  type ChartView,
  type OpenDocument,
} from "@agentic-office/contracts";
import type { DeckNodeKind, PartName } from "@agentic-office/types";
import {
  cacheDifferences,
  chartSource,
  chartTextItems,
  figuresFixed,
  linkedBook,
  type LinkedBook,
  idxOf,
  legendWords,
  openEmbedded,
  onFirst,
  paletteOf,
  perPoint,
  placesOf,
  readChart,
  seriesColours,
  type CacheDifference,
  type ChartAxis,
  type ChartPoints,
  type ChartRead,
} from "../charts/index.ts";
import { partXml } from "../opc/index.ts";
import { generalText, renderNumber } from "../sml/index.ts";
import type { PieceModel, SlideModel } from "../pml/index.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { LookFlag } from "./look.ts";
import type { DeckState } from "./state.ts";

/** A point as the chart's number format draws it; "" for an empty point. */
export function pointText(
  v: string | number | null,
  formatCode: string | null,
  date1904: boolean,
): string {
  if (v === null) return "";
  if (typeof v === "string") return v;
  if (formatCode === null || formatCode === "General") return generalText(v);
  const r = renderNumber({ kind: "number", n: v }, formatCode, date1904);
  return "shown" in r ? r.shown.trim() : generalText(v);
}

const shownPoints = (p: ChartPoints, date1904: boolean, most: number): string[] =>
  p.points.slice(0, most).map((v) => pointText(v, p.formatCode, date1904));

/** A difference in words: "series 2 point 3: the chart shows 10.1, the workbook holds 10.4". */
function differenceWords(d: CacheDifference, read: ChartRead): string {
  const at = `series ${d.series + 1}`;
  const s = read.series[d.series];
  const f = (v: string | number | null): string =>
    v === null ? "nothing" : `"${pointText(v, s?.values.formatCode ?? null, read.date1904)}"`;
  if (d.what === "count")
    return `${at}: the chart has ${String(d.shown)} points, its cells ${String(d.holds)}`;
  if (d.what === "name")
    return `${at}'s name: the chart shows ${f(d.shown)}, the workbook holds ${f(d.holds)}`;
  const which = d.what === "category" ? "category" : "point";
  return `${at} ${which} ${(d.point ?? 0) + 1}: the chart shows ${f(d.shown)}, the workbook holds ${f(d.holds)}`;
}

/** At most this many differences are named; the rest are counted. */
const DIFFERENCES = 3;

function dataOf(doc: OpenDocument, part: PartName, read: ChartRead): ChartDataView {
  const src = chartSource(doc, part, read);
  if (src.kind === "none") return { from: "none" };
  if (src.kind === "linked") return { from: "linked", target: src.target };
  const book = openEmbedded(doc, src.part);
  if (typeof book === "string") return { from: "unreadable", why: book };
  const diffs = cacheDifferences(read, book.model);
  const named = diffs.slice(0, DIFFERENCES).map((d) => differenceWords(d, read));
  const more = diffs.length - named.length;
  return { from: "embedded", differs: more > 0 ? [...named, `${more} more`] : named };
}

/** Why the tools leave a chart as it is; null when they read it whole. */
function readOnlyOf(read: ChartRead): string | null {
  if (read.ex) return "a chart type of Office 2016 or later, which this version does not read";
  if (read.plots.length === 0) return "its part does not read as a chart";
  return null;
}

/** Every series draws each point's value as its label. */
const labelledOf = (read: ChartRead): { labelled?: true } =>
  read.series.length > 0 && read.series.every((s) => s.showsValues) ? { labelled: true } : {};

/**
 * The chart a chart piece draws, or null for a piece that is not one or whose part does not read. `isWhole`: with every
 * point and series, however many.
 */
export function chartView(doc: OpenDocument, p: PieceModel, isWhole = false): ChartView | null {
  const [mostPoints, mostSeries] = isWhole ? [Number.POSITIVE_INFINITY, Number.POSITIVE_INFINITY] : [CHART_POINTS, CHART_SERIES];
  const part = p.kind === "chart" ? p.kept?.parts[0] : undefined;
  const x = part === undefined ? undefined : partXml(doc, part);
  if (part === undefined || x?.ok !== true) return null;
  const read = readChart(x.xml.tokens);
  const readOnly = readOnlyOf(read);
  const first = read.series[0];
  const categories = first?.categories ?? null;
  return {
    type: read.plots.map((q) => q.words).join(" and ") || "chart",
    title: read.titleDeleted ? null : (read.title?.text ?? null),
    axes: read.axes
      .filter((a) => !a.deleted)
      .map((a) => ({ axis: a.kind, title: a.title?.text ?? null })),
    legend: read.legend === null ? null : legendWords(read.legend),
    categories: categories === null ? [] : shownPoints(categories, read.date1904, mostPoints),
    categoryCount: categories?.count ?? 0,
    series: read.series.slice(0, mostSeries).map((s) => ({
      name: s.name?.text ?? null,
      values: shownPoints(s.values, read.date1904, mostPoints),
      count: s.values.count,
      labels: s.labels.map((l) => ({ point: l.point + 1, text: l.text.text })),
    })),
    moreSeries: Math.max(0, read.series.length - mostSeries),
    ...labelledOf(read),
    data: readOnly === null ? dataOf(doc, part, read) : { from: "none" },
    readOnly,
  };
}

/** Every category and value of a chart as it draws them, uncapped; null where chartView gives none. */
export function chartTable(
  doc: OpenDocument,
  p: PieceModel,
): {
  readonly categories: readonly string[];
  readonly series: readonly { readonly name: string; readonly values: readonly string[] }[];
} | null {
  const part = p.kind === "chart" ? p.kept?.parts[0] : undefined;
  const x = part === undefined ? undefined : partXml(doc, part);
  if (part === undefined || x?.ok !== true) return null;
  const read = readChart(x.xml.tokens);
  if (readOnlyOf(read) !== null) return null;
  const texts = (c: ChartPoints | undefined): string[] =>
    (c?.points ?? []).map((v) => pointText(v, c?.formatCode ?? null, read.date1904));
  return {
    categories: texts(read.series[0]?.categories),
    series: read.series.map((s) => ({ name: s.name?.text ?? "", values: texts(s.values) })),
  };
}

/** What a chart draws as figures: a scatter's or a bubble chart's points are places, so its series have x and it no categories. */
export interface ChartFigures {
  /** Why they cannot be written; null where they can. */
  readonly fixed: string | null;
  /** The workbook outside the file they come from; null for one packed in it, or none. */
  readonly source: LinkedBook | null;
  readonly categories: readonly string[];
  readonly series: readonly {
    readonly name: string;
    readonly values: readonly (number | null)[];
    readonly x?: readonly (number | null)[];
    readonly sizes?: readonly (number | null)[];
  }[];
}

/** Every point a chart draws, the values as the numbers its part holds; none for one that does not read. */
export function chartFigures(doc: OpenDocument, p: PieceModel): ChartFigures {
  const part = p.kind === "chart" ? p.kept?.parts[0] : undefined;
  const x = part === undefined ? undefined : partXml(doc, part);
  if (part === undefined || x?.ok !== true) return { fixed: "its part does not read as a chart", source: null, categories: [], series: [] };
  const read = readChart(x.xml.tokens);
  const numbers = (c: ChartPoints): (number | null)[] => c.points.map((v) => (typeof v === "number" ? v : null));
  const isPlaced = (s: ChartRead["series"][number]): boolean => /^(?:scatter|bubble)Chart$/u.test(read.plots[s.plot]?.local ?? "");
  // The longest list names each category that any series has a value for.
  const across = read.series.filter((s) => !isPlaced(s)).reduce<ChartPoints | null>((a, s) => (a === null || s.categories.points.length > a.points.length ? s.categories : a), null);
  return {
    fixed: readOnlyOf(read) ?? figuresFixed(doc, part, x.xml.tokens, read),
    source: linkedBook(doc, part, read),
    categories: (across?.points ?? []).map((v) => pointText(v, across?.formatCode ?? null, read.date1904)),
    series: read.series.map((s) => ({
      name: s.name?.text ?? "",
      values: numbers(s.values),
      ...(isPlaced(s) ? { x: numbers(s.categories) } : {}),
      ...(s.sizes === undefined ? {} : { sizes: numbers(s.sizes) }),
    })),
  };
}

/** A chart's words and points as one line, for the effect guard: what it draws, never what its workbook holds. */
export function chartKey(doc: OpenDocument, p: PieceModel): string | null {
  const part = p.kind === "chart" ? p.kept?.parts[0] : undefined;
  const x = part === undefined ? undefined : partXml(doc, part);
  if (part === undefined || x?.ok !== true) return null;
  const r = readChart(x.xml.tokens);
  return JSON.stringify([
    r.plots.map((q) => q.words),
    r.titleDeleted ? null : (r.title?.text ?? null),
    r.axes.map((a) => a.title?.text ?? null),
    r.series.map((s) => [
      s.name?.text ?? null,
      s.categories.points,
      s.values.points,
      s.labels.map((l) => [l.point, l.text.text]),
    ]),
  ]);
}

/** A chart's words by place, its alt text last; null for a chart this version does not read. */
export function chartTexts(
  doc: OpenDocument,
  p: PieceModel,
): { readonly place: string; readonly text: string }[] | null {
  const part = p.kind === "chart" ? p.kept?.parts[0] : undefined;
  const x = part === undefined ? undefined : partXml(doc, part);
  if (part === undefined || x?.ok !== true) return null;
  const r = readChart(x.xml.tokens);
  if (r.ex || r.plots.length === 0) return null;
  const items = chartTextItems(x.xml.tokens, r).map((i) => ({ place: i.place, text: i.text }));
  return p.alt === null || p.alt === "" ? items : [...items, { place: "alt text", text: p.alt }];
}

/** Each series' colour by its theme name ("accent2") as the chart draws it, the first `most`; null: no chart. */
export function chartColours(doc: OpenDocument, p: PieceModel, most: number = CHART_SERIES): string[] | null {
  const part = p.kind === "chart" ? p.kept?.parts[0] : undefined;
  const x = part === undefined ? undefined : partXml(doc, part);
  if (part === undefined || x?.ok !== true) return null;
  const t = x.xml.tokens;
  const r = readChart(t);
  const plot = r.plots[0];
  if (plot === undefined || (r.plots.length > 1 && placesOf(t, r) === null)) return null;
  const sers = r.series
    .slice(0, most)
    .map((s, i) => ({ el: s.el, idx: idxOf(t, s.el, i) }));
  if (perPoint(t, plot.el, r.series.length)) return sers.map(() => "a colour per point");
  return seriesColours(t, sers, paletteOf(doc, part, t)).map((c) => c.name);
}

export interface ChartAt {
  readonly kind: DeckNodeKind;
  readonly path: readonly number[];
  readonly texts: readonly { readonly place: string; readonly text: string }[];
}

/** The slide's charts whose words this reads, members of groups among them, in tree order. */
export function chartsOfSlide(state: DeckState, slide: SlideModel): ChartAt[] {
  const out: ChartAt[] = [];
  const walk = (ps: readonly PieceModel[], base: readonly number[]): void =>
    ps.forEach((p, i) => {
      const path = [...base, i];
      const texts = p.kind === "chart" ? chartTexts(state.doc, p) : null;
      if (texts !== null) out.push({ kind: base.length > 0 ? "member" : "piece", path, texts });
      walk(p.children, path);
    });
  walk(slide.pieces, []);
  return out;
}

/** A code that draws a number with no separator and no sign: General, 0, 0.0. */
const BARE = /^(General|0(\.0+)?)$/iu;
/** A number this large drawn bare reads as unfinished. */
const FIVE_DIGITS = 10_000;

/** The code a value axis draws its numbers in: its own, else the values'. */
function axisCode(read: ChartRead, axis: ChartAxis): string {
  const own = read.series[0]?.values.formatCode ?? null;
  return axis.format === null || axis.format.linked ? (own ?? "General") : axis.format.code;
}

/** A value axis that draws its numbers bare at five digits or more. */
function bareAxis(t: XmlTokens, read: ChartRead): LookFlag | null {
  const axis = read.axes.find((a) => a.kind === "value");
  if (axis === undefined || axis.deleted) return null;
  const first = onFirst(t, read);
  const code = axisCode(read, axis);
  if (!BARE.test(code.trim())) return null;
  const values = read.series.flatMap((s) =>
    first.has(s.el) ? s.values.points.map((v) => (typeof v === "number" ? Math.abs(v) : 0)) : [],
  );
  const largest = Math.max(0, ...values);
  return largest < FIVE_DIGITS
    ? null
    : { flag: "bare_axis", shows: pointText(largest, code, read.date1904) };
}

const BARS: ReadonlySet<string> = new Set(["barChart", "bar3DChart"]);
/**
 * An automatic value axis starts above zero where every value is above zero and the smallest is more than five-sixths
 * of the largest (inference: Excel's automatic axis limits as chart writers describe them).
 */
const CLOSE = 5 / 6;

/** A bar or column chart's value axis that starts above zero: at its own minimum, or on its own for close values. */
function raisedAxis(t: XmlTokens, read: ChartRead): LookFlag | null {
  // What else stands on the bars' axis moves its start too.
  const first = onFirst(t, read);
  const axis = read.axes.find((a) => a.kind === "value");
  if (!read.plots.some((p) => BARS.has(p.local) && first.has(p.el)) || axis === undefined) return null;
  if (axis.min !== null)
    return axis.min > 0
      ? {
          flag: "axis_above_zero",
          starts: pointText(axis.min, axisCode(read, axis), read.date1904),
        }
      : null;
  const values = read.series.flatMap((s) =>
    first.has(s.el) ? s.values.points.filter((v): v is number => typeof v === "number") : [],
  );
  const [lo, hi] = [Math.min(...values), Math.max(...values)];
  return values.length > 0 && lo > 0 && lo > hi * CLOSE
    ? { flag: "axis_above_zero", starts: null }
    : null;
}

/** A chart's value axis flags: bare numbers, and bars drawn from above zero; none for any other piece. */
function axisFlags(doc: OpenDocument, p: PieceModel): LookFlag[] {
  const part = p.kind === "chart" ? p.kept?.parts[0] : undefined;
  const x = part === undefined ? undefined : partXml(doc, part);
  if (part === undefined || x?.ok !== true) return [];
  const read = readChart(x.xml.tokens);
  return [bareAxis(x.xml.tokens, read), raisedAxis(x.xml.tokens, read)].filter((f) => f !== null);
}

/** Each chart of the slide, a group's member among them, with its value axis flags, by its path ("2.1"). */
export function chartAxisFlags(
  doc: OpenDocument,
  slide: SlideModel,
): ReadonlyMap<string, readonly LookFlag[]> {
  const out = new Map<string, readonly LookFlag[]>();
  const walk = (ps: readonly PieceModel[], base: readonly number[]): void =>
    ps.forEach((p, i) => {
      const path = [...base, i];
      const fs = axisFlags(doc, p);
      if (fs.length > 0) out.set(path.join("."), fs);
      walk(p.children, path);
    });
  walk(slide.pieces, []);
  return out;
}
