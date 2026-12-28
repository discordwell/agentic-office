// The one reader of a DrawingML chart part (ECMA-376 Part 1), for decks and workbooks alike: plots, title, axes,
// legend and series, the caches as the part holds them and the references they were read from. It reads and never
// writes, so the part stays byte-identical until a writer splices it at the tokens this gives.
import type { ChartStack } from "@agentic-office/types";
import { childElements, localName, tagName, textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { attr, bool, descendants, int, isEl, kid, kids, num, relId } from "../sml/xml.ts";
import { CHART } from "../sml/strict.ts";
import type {
  ChartAxis,
  ChartLabel,
  ChartPlot,
  ChartPoints,
  ChartRead,
  ChartSeries,
  ChartText,
} from "./model.ts";

export const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
export const CHART_EX = "http://schemas.microsoft.com/office/drawing/2014/chartex";
/** What Word 2013 and later add to a chart: series a filter hides, labels taken from cells. */
export const C15 = "http://schemas.microsoft.com/office/drawing/2012/chart";
export { CHART };

const TYPES: Readonly<Record<string, string>> = {
  lineChart: "line",
  line3DChart: "3-D line",
  pieChart: "pie",
  pie3DChart: "3-D pie",
  doughnutChart: "doughnut",
  ofPieChart: "pie of pie",
  areaChart: "area",
  area3DChart: "3-D area",
  scatterChart: "scatter",
  radarChart: "radar",
  bubbleChart: "bubble",
  stockChart: "stock",
  surfaceChart: "surface",
  surface3DChart: "3-D surface",
};
const GROUPING: Readonly<Record<string, string>> = {
  clustered: "clustered",
  stacked: "stacked",
  percentStacked: "100% stacked",
  standard: "",
};
const STACKS: Readonly<Record<string, ChartStack>> = {
  stacked: "stacked",
  percentStacked: "percent",
};
const AXES: Readonly<Record<string, ChartAxis["kind"]>> = {
  catAx: "category",
  valAx: "value",
  dateAx: "date",
  serAx: "series",
};

function plotWords(t: XmlTokens, el: number, local: string): string {
  if (local !== "barChart" && local !== "bar3DChart") {
    const g = kid(t, el, "grouping", CHART);
    const grouping = g === undefined ? "" : (GROUPING[attr(t, g, "val") ?? ""] ?? "");
    const base = TYPES[local] ?? local;
    return local === "lineChart" || local === "areaChart"
      ? [grouping, base].filter((w) => w !== "").join(" ")
      : base;
  }
  const dir = kid(t, el, "barDir", CHART);
  const grouping = kid(t, el, "grouping", CHART);
  const shape = dir !== undefined && attr(t, dir, "val") === "bar" ? "bar" : "column";
  const g = grouping === undefined ? "clustered" : (attr(t, grouping, "val") ?? "clustered");
  return [local === "bar3DChart" ? "3-D" : "", GROUPING[g] ?? g, shape]
    .filter((w) => w !== "")
    .join(" ");
}

/** The text of a c:rich: its paragraphs' runs, paragraphs joined by a space or `between`. */
export function richText(t: XmlTokens, rich: number, between = " "): string {
  return kids(t, rich, "p", A)
    .map((p) =>
      childElements(t, p)
        .flatMap((r) => {
          const name = localName(tagName(t, r));
          if (name === "br") return ["\n"];
          if (name !== "r" && name !== "fld") return [];
          const x = kid(t, r, "t", A);
          return x === undefined ? [] : [textContent(t, x)];
        })
        .join(""),
    )
    .join(between);
}

/** A c:tx: rich text, a c:strRef's first cached point, or a typed c:v. */
export function textOf(t: XmlTokens, tx: number | undefined): ChartText | null {
  if (tx === undefined) return null;
  const rich = kid(t, tx, "rich", CHART);
  if (rich !== undefined) return { text: richText(t, rich), from: "rich", ref: null, el: tx };
  const ref = kid(t, tx, "strRef", CHART);
  if (ref !== undefined) {
    const f = kid(t, ref, "f", CHART);
    const pts = pointsOf(t, kid(t, ref, "strCache", CHART), "text");
    const first = pts.points[0];
    return {
      text: typeof first === "string" ? first : "",
      from: "cell",
      ref: f === undefined ? null : textContent(t, f).trim(),
      el: tx,
    };
  }
  const v = kid(t, tx, "v", CHART);
  return v === undefined ? null : { text: textContent(t, v), from: "typed", ref: null, el: tx };
}

/** A cache or a literal's points by c:idx, ptCount long. */
export function pointsOf(
  t: XmlTokens,
  cache: number | undefined,
  kind: "text" | "number",
): { count: number; points: (string | number | null)[]; formatCode: string | null } {
  if (cache === undefined) return { count: 0, points: [], formatCode: null };
  const countEl = kid(t, cache, "ptCount", CHART);
  const pts = kids(t, cache, "pt", CHART);
  const stated = countEl === undefined ? null : int(attr(t, countEl, "val"));
  const idx = pts.map((p) => int(attr(t, p, "idx")) ?? -1);
  const count = idx.reduce((most, i) => Math.max(most, i + 1), stated ?? 0);
  const points: (string | number | null)[] = Array.from({ length: count }, () => null);
  for (const [k, p] of pts.entries()) {
    const i = idx[k] ?? -1;
    const v = kid(t, p, "v", CHART);
    if (i < 0 || v === undefined) continue;
    const text = textContent(t, v);
    points[i] = kind === "number" ? num(text) : text;
  }
  const fc = kid(t, cache, "formatCode", CHART);
  return { count, points, formatCode: fc === undefined ? null : textContent(t, fc) };
}

const NO_POINTS: ChartPoints = {
  ref: null,
  kind: "none",
  literal: false,
  formatCode: null,
  count: 0,
  points: [],
  el: null,
};

/** A c:cat, c:val, c:xVal or c:yVal. */
function dataOf(t: XmlTokens, el: number | undefined): ChartPoints {
  if (el === undefined) return NO_POINTS;
  const holder = childElements(t, el)[0];
  if (holder === undefined) return { ...NO_POINTS, el };
  const local = localName(tagName(t, holder));
  const f = kid(t, holder, "f", CHART);
  const ref = f === undefined ? null : textContent(t, f).trim();
  const read = (
    cache: number | undefined,
    kind: "text" | "number",
    literal: boolean,
  ): ChartPoints => ({ ref, kind, literal, el, ...pointsOf(t, cache, kind) });
  switch (local) {
    case "strRef":
      return read(kid(t, holder, "strCache", CHART), "text", false);
    case "numRef":
      return read(kid(t, holder, "numCache", CHART), "number", false);
    case "strLit":
      return read(holder, "text", true);
    case "numLit":
      return read(holder, "number", true);
    case "multiLvlStrRef": {
      const cache = kid(t, holder, "multiLvlStrCache", CHART);
      const lvl = cache === undefined ? undefined : kids(t, cache, "lvl", CHART)[0];
      const count = cache === undefined ? undefined : kid(t, cache, "ptCount", CHART);
      const inner = pointsOf(t, lvl, "text");
      const stated = count === undefined ? null : int(attr(t, count, "val"));
      return {
        ...read(undefined, "text", false),
        ...inner,
        kind: "multi",
        count: stated ?? inner.count,
      };
    }
    default:
      return { ...NO_POINTS, el };
  }
}

function labelsOf(t: XmlTokens, ser: number): ChartLabel[] {
  const d = kid(t, ser, "dLbls", CHART);
  if (d === undefined) return [];
  return kids(t, d, "dLbl", CHART).flatMap((l) => {
    const idx = kid(t, l, "idx", CHART);
    const point = idx === undefined ? null : int(attr(t, idx, "val"));
    const text = textOf(t, kid(t, l, "tx", CHART));
    return point === null || text === null ? [] : [{ point, text }];
  });
}

/** Whether c:dLbls under `holder` shows each point's value; null when it has none. */
function showsValues(t: XmlTokens, holder: number): boolean | null {
  const d = kid(t, holder, "dLbls", CHART);
  if (d === undefined) return null;
  const v = kid(t, d, "showVal", CHART);
  return v !== undefined && bool(attr(t, v, "val"), true);
}

function seriesOf(t: XmlTokens, plot: number, at: number): ChartSeries[] {
  const all = showsValues(t, plot) ?? false;
  const sizesOf = (s: number): Pick<ChartSeries, "sizes"> => {
    const el = kid(t, s, "bubbleSize", CHART);
    return el === undefined ? {} : { sizes: dataOf(t, el) };
  };
  return kids(t, plot, "ser", CHART).map((s) => ({
    plot: at,
    el: s,
    name: textOf(t, kid(t, s, "tx", CHART)),
    categories: dataOf(t, kid(t, s, "cat", CHART) ?? kid(t, s, "xVal", CHART)),
    values: dataOf(t, kid(t, s, "val", CHART) ?? kid(t, s, "yVal", CHART)),
    labels: labelsOf(t, s),
    showsValues: showsValues(t, s) ?? all,
    ...sizesOf(s),
  }));
}

/** A c:title's text; null when it has none of its own (an automatic title, or none). */
function titleOf(t: XmlTokens, holder: number | undefined): ChartText | null {
  const title = holder === undefined ? undefined : kid(t, holder, "title", CHART);
  return title === undefined ? null : textOf(t, kid(t, title, "tx", CHART));
}

/** A scatter's axis across: with no category or date axis, the first value axis at the bottom or top, whose values
 * the series' c:xVal hold, read as its category axis as those values read as its categories. */
function acrossOf(t: XmlTokens, els: readonly number[]): number | undefined {
  const local = (a: number): string => localName(tagName(t, a));
  if (els.some((a) => local(a) === "catAx" || local(a) === "dateAx")) return undefined;
  return els.find((a) => {
    const pos = kid(t, a, "axPos", CHART);
    const at = pos === undefined ? undefined : attr(t, pos, "val");
    return local(a) === "valAx" && (at === "b" || at === "t");
  });
}

function axesOf(t: XmlTokens, area: number): ChartAxis[] {
  const els = childElements(t, area);
  const across = acrossOf(t, els);
  return els.flatMap((a) => {
    const kind = a === across ? "category" : AXES[localName(tagName(t, a))];
    if (kind === undefined || !isEl(t, a, localName(tagName(t, a)), CHART)) return [];
    const del = kid(t, a, "delete", CHART);
    const fmt = kid(t, a, "numFmt", CHART);
    const code = fmt === undefined ? undefined : attr(t, fmt, "formatCode");
    const scaling = kid(t, a, "scaling", CHART);
    const bound = (end: "min" | "max"): number | null => {
      const b = scaling === undefined ? undefined : kid(t, scaling, end, CHART);
      return b === undefined ? null : num(attr(t, b, "val"));
    };
    return [
      {
        kind,
        el: a,
        title: titleOf(t, a),
        deleted: del !== undefined && bool(attr(t, del, "val"), true),
        format:
          fmt === undefined || code === undefined
            ? null
            : { code, linked: bool(attr(t, fmt, "sourceLinked"), false) },
        min: bound("min"),
        max: bound("max"),
      },
    ];
  });
}

const EMPTY: Omit<ChartRead, "ex" | "date1904" | "data" | "autoUpdate"> = {
  plots: [],
  title: null,
  titleDeleted: false,
  axes: [],
  legend: null,
  series: [],
};

const READ = new WeakMap<XmlTokens, ChartRead>();

/** The chart a part draws, read once. A chartex part, or a part with no c:chart, reads with no plots. */
export function readChart(t: XmlTokens): ChartRead {
  const read = READ.get(t) ?? readAnew(t);
  READ.set(t, read);
  return read;
}

function readAnew(t: XmlTokens): ChartRead {
  if (isEl(t, t.root, "chartSpace", CHART_EX)) {
    const plots: ChartPlot[] = descendants(t, t.root, "series", CHART_EX).map((s) => ({
      local: "series",
      el: s,
      words: attr(t, s, "layoutId") ?? "chart",
      stack: null,
    }));
    return { ...EMPTY, ex: true, plots, data: null, autoUpdate: false, date1904: false };
  }
  const d1904 = kid(t, t.root, "date1904", CHART);
  const external = kid(t, t.root, "externalData", CHART);
  const auto = external === undefined ? undefined : kid(t, external, "autoUpdate", CHART);
  const base = {
    ex: false,
    date1904: d1904 !== undefined && bool(attr(t, d1904, "val"), true),
    data: external === undefined ? null : (relId(t, external) ?? null),
    autoUpdate: auto !== undefined && bool(attr(t, auto, "val"), true),
  };
  const chart = kid(t, t.root, "chart", CHART);
  const area = chart === undefined ? undefined : kid(t, chart, "plotArea", CHART);
  if (chart === undefined || area === undefined) return { ...EMPTY, ...base };
  const plotEls = childElements(t, area).filter((c) => {
    const name = localName(tagName(t, c));
    return name.endsWith("Chart") && isEl(t, c, name, CHART);
  });
  const plots = plotEls.map((el) => {
    const local = localName(tagName(t, el));
    const g = kid(t, el, "grouping", CHART);
    const stack = STACKS[(g === undefined ? undefined : attr(t, g, "val")) ?? ""] ?? null;
    return { local, el, words: plotWords(t, el, local), stack };
  });
  const deleted = kid(t, chart, "autoTitleDeleted", CHART);
  const legend = kid(t, chart, "legend", CHART);
  const pos = legend === undefined ? undefined : kid(t, legend, "legendPos", CHART);
  return {
    ...base,
    plots,
    title: titleOf(t, chart),
    titleDeleted: deleted !== undefined && bool(attr(t, deleted, "val"), true),
    axes: firstPairFirst(t, plots, axesOf(t, area)),
    legend: legend === undefined ? null : pos === undefined ? "b" : (attr(t, pos, "val") ?? "b"),
    series: inOrder(t, plotEls.flatMap((el, i) => seriesOf(t, el, i)), plots.length),
  };
}

/** The series of a chart that combines plots in the order it draws them, their c:order; of another, as they stand. */
function inOrder(t: XmlTokens, series: readonly ChartSeries[], plots: number): readonly ChartSeries[] {
  const order = (s: ChartSeries): number => {
    const o = kid(t, s.el, "order", CHART);
    return (o === undefined ? null : int(attr(t, o, "val"))) ?? s.el;
  };
  return plots < 2 ? series : series.toSorted((a, b) => order(a) - order(b));
}

export const valOf = (t: XmlTokens, el: number, local: string): string | undefined => {
  const k = kid(t, el, local, CHART);
  return k === undefined ? undefined : attr(t, k, "val");
};
/** The ids of the axes a plot draws on. */
export const axisIds = (t: XmlTokens, plot: number): string[] => kids(t, plot, "axId", CHART).map((a) => attr(t, a, "val") ?? "");

/** The ids of the first pair of axes: a plot's whose value axis does not cross at the end, as a second one's does. */
export function firstPair(t: XmlTokens, { plots, axes }: Pick<ChartRead, "plots" | "axes">): readonly string[] {
  const pairs = plots.map((p) => axisIds(t, p.el));
  const atEnd = (ids: readonly string[]): boolean =>
    axes.some((a) => a.kind === "value" && ids.includes(valOf(t, a.el, "axId") ?? "") && valOf(t, a.el, "crosses") === "max");
  return pairs.find((ids) => !atEnd(ids)) ?? pairs[0] ?? [];
}

/** The axes of a chart that combines plots, the first pair before the second; of another, as they stand. */
function firstPairFirst(t: XmlTokens, plots: readonly ChartPlot[], axes: readonly ChartAxis[]): readonly ChartAxis[] {
  if (plots.length < 2) return axes;
  const first = firstPair(t, { plots, axes });
  const second = (a: ChartAxis): number => (first.includes(valOf(t, a.el, "axId") ?? "") ? 0 : 1);
  return axes.toSorted((a, b) => second(a) - second(b));
}

/** The plots and series drawn on the first pair of axes, every one where the chart has no other. */
export function onFirst(t: XmlTokens, read: ChartRead): ReadonlySet<number> {
  const first = firstPair(t, read).join();
  const plots = read.plots.flatMap((p) => (read.plots.length < 2 || axisIds(t, p.el).join() === first ? [p.el] : []));
  return new Set([...plots, ...read.series.flatMap((s) => (plots.includes(read.plots[s.plot]?.el ?? -1) ? [s.el] : []))]);
}
