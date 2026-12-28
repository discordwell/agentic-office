// What a chart shows, as data: its title, its kind in a word, its categories as its axis draws them and each series'
// points as numbers. A scatter's and a bubble chart's points have an x in the place of a category.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { CHART } from "../sml/strict.ts";
import { attr, descendants, int, kid, kids, num } from "../sml/xml.ts";
import { childElements, textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { cellLabels } from "./cell-labels.ts";
import { figuresSource, kindKept } from "./figures.ts";
import type { ChartPoints, ChartRead, ChartSeries } from "./model.ts";
import { pointText } from "./point-text.ts";
import { A, CHART_EX, richText, textOf } from "./read.ts";
import { hiddenSeries } from "./series-look.ts";

type Numbers = readonly (number | null)[];
export interface ShownSeries {
  readonly name: string;
  readonly values: Numbers;
  /** Of a scatter or a bubble chart: where each value stands across. */
  readonly x?: Numbers;
  /** Of a bubble chart: how large each bubble is. */
  readonly sizes?: Numbers;
}
export interface ChartShown {
  /** As the page shows it: its own words, or those the application puts there, as the name of its one series. */
  readonly title: string | null;
  /** "column", "line", "pie"; of a chart that combines them "column and line". */
  readonly kind: string;
  /** Those of several levels with the outer ones first, "2027 Q1"; none for a chart of x values. */
  readonly categories: readonly string[];
  /** Each with as many values as the chart has categories. */
  readonly series: readonly ShownSeries[];
}

/** What a chart of Office 2016 and later is called, by its series' layoutId. */
const EX_KINDS: Readonly<Record<string, string>> = {
  boxWhisker: "box and whisker",
  clusteredColumn: "histogram",
  paretoLine: "pareto",
  regionMap: "map",
};
/** How a plot stacks its series and stands in space, which its kind leaves out. */
const LOOK = /^(?:3-D )?(?:clustered |stacked |100% stacked )?/u;
const ACROSS = new Set(["scatterChart", "bubbleChart"]);
/** Whether its points stand at x values and not over categories. */
export const byX = (read: ChartRead): boolean => read.plots.some((p) => ACROSS.has(p.local));

const kindOf = (read: ChartRead): string =>
  [...new Set(read.plots.map((p) => (read.ex ? (EX_KINDS[p.words] ?? p.words) : p.words.replace(LOOK, ""))))].join(" and ");

const numbers = (p: readonly (string | number | null)[]): (number | null)[] => p.map((v) => (typeof v === "number" ? v : null));
const upTo = (n: number): number[] => Array.from({ length: n }, (_, i) => i + 1);
const filled = (values: Numbers, n: number): Numbers => (values.length >= n ? values : [...values, ...Array.from({ length: n - values.length }, () => null)]);

/** The names of categories on several levels, each outer one said of every category under it. */
function levels(t: XmlTokens, c: ChartPoints): string[] {
  const holder = c.el === null ? undefined : childElements(t, c.el)[0];
  const cache = holder === undefined ? undefined : kid(t, holder, "multiLvlStrCache", CHART);
  const lvls = (cache === undefined ? [] : kids(t, cache, "lvl", CHART)).map((l) => pointsIn(t, l, CHART));
  return upTo(c.count).map((n) =>
    lvls
      .map((l, k) => (k === 0 ? l.get(n - 1) : [...l].findLast(([i]) => i < n)?.[1]))
      .toReversed()
      .filter((x) => x !== undefined && x !== "")
      .join(" "),
  );
}

/** A level's points by their place, in the order of their places. */
function pointsIn(t: XmlTokens, holder: number, ns: string): Map<number, string> {
  const at = kids(t, holder, "pt", ns).flatMap((p) => {
    const [i, v] = [int(attr(t, p, "idx")), ns === CHART ? kid(t, p, "v", CHART) : p];
    return i === null || v === undefined ? [] : [[i, textContent(t, v)] as const];
  });
  return new Map(at.sort(([a], [b]) => a - b));
}

/** The names under a chart's points; those the application counts where it has none of its own. */
export function categoriesShown(t: XmlTokens, read: ChartRead): string[] {
  const c = read.series[0]?.categories;
  const n = read.series.reduce((most, s) => Math.max(most, s.values.count), c?.count ?? 0);
  if (c === undefined || c.kind === "none") return upTo(n).map(String);
  const names = c.kind === "multi" ? levels(t, c) : c.points.map((v) => pointText(v, c.formatCode, read.date1904));
  return [...names, ...Array.from({ length: Math.max(0, n - names.length) }, () => "")];
}

/** A chart's title, and whose words it is: its own, its one series', the application's for one with none yet, or no title. */
export function titleShown(t: XmlTokens, read: ChartRead): { readonly text: string | null; readonly of: "chart" | "series" | "application" | "none" } {
  const none = { text: null, of: "none" } as const;
  if (read.titleDeleted) return none;
  if (read.title !== null) {
    const rich = kid(t, read.title.el, "rich", CHART);
    return { text: rich === undefined ? read.title.text : richText(t, rich, "\n"), of: "chart" };
  }
  const [one, ...more] = read.series;
  if (one?.name != null && more.length === 0) return { text: one.name.text, of: "series" };
  const chart = kid(t, t.root, "chart", CHART);
  return chart !== undefined && kid(t, chart, "title", CHART) !== undefined ? { text: "Chart Title", of: "application" } : none;
}

export function chartShown(t: XmlTokens, read: ChartRead): ChartShown {
  if (read.ex) return exShown(t, read);
  const across = byX(read);
  const categories = across ? [] : categoriesShown(t, read);
  const series = read.series.map((s, i): ShownSeries => {
    const [name, values] = [s.name?.text ?? `Series ${i + 1}`, numbers(s.values.points)];
    if (!across) return { name, values: filled(values, categories.length) };
    const n = Math.max(s.values.count, s.categories.count);
    const x = s.categories.kind === "number" ? numbers(s.categories.points) : upTo(n);
    const held = kid(t, s.el, "bubbleSize", CHART);
    const sizes = held === undefined ? {} : { sizes: filled(cached(t, held), n) };
    return { name, values: filled(values, n), x: filled(x, n), ...sizes };
  });
  return { title: titleShown(t, read).text, kind: kindOf(read), categories, series };
}

/** The points a c:bubbleSize caches. */
function cached(t: XmlTokens, el: number): Numbers {
  const [cache] = descendants(t, el, "numCache", CHART).concat(descendants(t, el, "numLit", CHART));
  const at = cache === undefined ? new Map<number, string>() : pointsIn(t, cache, CHART);
  return upTo(Math.max(-1, ...at.keys()) + 1).map((n) => num(at.get(n - 1)));
}

/** A chart of Office 2016 and later (cx:chartSpace): each series over the data it names. */
function exShown(t: XmlTokens, read: ChartRead): ChartShown {
  const one = (el: number | undefined, ...path: readonly string[]): number | undefined =>
    path.reduce<number | undefined>((at, name) => (at === undefined ? undefined : descendants(t, at, name, CHART_EX)[0]), el);
  const words = (tx: number | undefined): string | null => {
    const v = one(tx, "v");
    if (v !== undefined) return textContent(t, v);
    const runs = tx === undefined ? [] : descendants(t, tx, "t", A);
    return runs.length === 0 ? null : runs.map((r) => textContent(t, r)).join("");
  };
  const data = new Map(descendants(t, t.root, "data", CHART_EX).map((d) => [attr(t, d, "id"), d] as const));
  const pointsOf = (dims: readonly number[]): Map<number, string>[] => (dims[0] === undefined ? [] : kids(t, dims[0], "lvl", CHART_EX).map((l) => pointsIn(t, l, CHART_EX)));
  const most = (ls: readonly Map<number, string>[]): number => Math.max(-1, ...ls.flatMap((l) => [...l.keys()])) + 1;
  const drawn = read.plots.flatMap((p, i) => {
    const id = kid(t, p.el, "dataId", CHART_EX);
    const d = id === undefined ? undefined : data.get(attr(t, id, "val"));
    if (d === undefined) return [];
    const names = pointsOf(kids(t, d, "strDim", CHART_EX));
    const [values = new Map<number, string>()] = pointsOf(kids(t, d, "numDim", CHART_EX));
    const n = Math.max(most(names), most([values]));
    const categories = upTo(n).map((k) => names.map((l) => l.get(k - 1) ?? "").toReversed().filter((x) => x !== "").join(" "));
    const name = words(kid(t, p.el, "tx", CHART_EX)) ?? `Series ${i + 1}`;
    return [{ categories: names.length === 0 ? upTo(n).map(String) : categories, series: { name, values: upTo(n).map((k) => num(values.get(k - 1))) } }];
  });
  const chart = kid(t, t.root, "chart", CHART_EX);
  return {
    title: words(chart === undefined ? undefined : kid(t, chart, "title", CHART_EX)),
    kind: kindOf(read) || "chart",
    categories: drawn[0]?.categories ?? [],
    series: drawn.map((d) => d.series),
  };
}

/** What a chart draws beside a series' figures that no figure changes. */
export interface Beside {
  /** Its labels in words of their own, by the points it draws: those somebody typed, not one of fields, which the application words, and those taken from cells. */
  readonly typed: ReadonlyMap<number, string>;
  readonly fromCells: ReadonlyMap<number, string>;
  /** Its error bars have an amount for each point, by its place. */
  readonly amounts: boolean;
  /** It has a trend line, which over categories runs by the points' places. */
  readonly trend: boolean;
}
export function besideOf(t: XmlTokens, series: ChartSeries): Beside {
  const drawn = (labels: readonly (readonly [number, string])[]) => new Map(labels.filter(([point, text]) => text.trim() !== "" && (series.values.points[point] ?? null) !== null));
  const taken = cellLabels(t, series.el);
  const amounts = kids(t, series.el, "errBars", CHART).flatMap((e) => descendants(t, e, "ptCount", CHART)).some((n) => (int(attr(t, n, "val")) ?? 0) > 1);
  return {
    typed: drawn(series.labels.flatMap(({ point, text: { from, el, text } }) => (from === "rich" && descendants(t, el, "fld", A).length === 0 ? [[point, text] as const] : []))),
    fromCells: drawn(taken?.drawn === true ? taken.texts.map((text, i) => [i, text ?? ""] as const) : []),
    amounts,
    trend: kid(t, series.el, "trendline", CHART) !== undefined,
  };
}

/** The names of the series that Word's chart filter hides. */
export const hiddenNames = (t: XmlTokens): string[] => hiddenSeries(t).map((el) => textOf(t, kid(t, el, "tx", CHART))?.text ?? "");

/** Why no other figures can be given to a chart, as a sentence's end; null where they can. */
export function figuresKept(doc: OpenDocument, part: PartName, t: XmlTokens, read: ChartRead): string | null {
  if (read.ex) return `ao reads a ${kindOf(read)} chart and writes none`;
  const kind = kindKept(t, read);
  if (kind !== null) return read.plots.length === 0 ? "its part does not read as a chart" : `ao writes no figures into a chart of this kind (${read.plots.map((p) => p.words).join(" and ")})`;
  if (read.series.length === 0) return "it draws no series whose look a new one could take";
  const src = figuresSource(doc, part, read);
  return src.kind === "linked" && read.autoUpdate ? `its figures come from a workbook outside the file (${src.target}), which the application reads again when it opens the file` : null;
}
