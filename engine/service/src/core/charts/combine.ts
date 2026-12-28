// Columns, lines and areas in one chart, some of them on a second value axis (ECMA-376 Part 1): a plot area holds one
// plot of each kind an axis draws, each naming its pair of axes. placeSeries puts each series in the plot asked for,
// its colour, words and points as they were: a plot nothing had is made, in the order Excel writes them (areas under
// columns under lines, the second axis's last), one left empty goes, and the second pair of axes comes and goes with
// the series on it, drawn as the first pair is.
import type { ChartSeriesKind, ChartSeriesPlace } from "@agentic-office/types";
import { CHART } from "../sml/strict.ts";
import { attr, kid } from "../sml/xml.ts";
import { childElements, elementRange, localName, tagName } from "../xml/access.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import { tokenizeXml, type XmlTokens } from "../xml/tokenize.ts";
import { endsSplices } from "./dress.ts";
import { labelFormatSplices } from "./format.ts";
import type { ChartAxis, ChartRead } from "./model.ts";
import { axisIds, firstPair, readChart } from "./read.ts";
import { asKind } from "./series-kind.ts";

/** Excel's order of plots, from the back. */
const KINDS: readonly ChartSeriesKind[] = ["area", "column", "line"];
const PLOT: Readonly<Record<ChartSeriesKind, string>> = { area: "areaChart", column: "barChart", line: "lineChart" };

const rank = (x: ChartSeriesPlace): number => KINDS.indexOf(x.as) + (x.second ? KINDS.length : 0);

const valOf = (t: XmlTokens, el: number, local: string): string | undefined => {
  const k = kid(t, el, local, CHART);
  return k === undefined ? undefined : attr(t, k, "val");
};

function kindOf(t: XmlTokens, plot: number): ChartSeriesKind | null {
  const kind = KINDS.find((k) => PLOT[k] === localName(tagName(t, plot))) ?? null;
  return kind === "column" && valOf(t, plot, "barDir") === "bar" ? null : kind;
}

/** The second value axis, where the chart draws one; null with none. */
export function secondValueAxis(t: XmlTokens, read: ChartRead): ChartAxis | null {
  const first = firstPair(t, read);
  return read.axes.find((a) => a.kind === "value" && !first.includes(valOf(t, a.el, "axId") ?? "")) ?? null;
}

/** Each plot's kind and axis; null for a chart with another plot or two of a kind on an axis. */
function plotPlaces(t: XmlTokens, read: ChartRead): ChartSeriesPlace[] | null {
  const first = firstPair(t, read).join();
  const places = read.plots.flatMap((p): ChartSeriesPlace[] => {
    const as = kindOf(t, p.el);
    return as === null ? [] : [{ as, second: axisIds(t, p.el).join() !== first }];
  });
  const whole = places.length === read.plots.length && new Set(places.map(rank)).size === places.length;
  return whole && places.length > 0 ? places : null;
}

/** What a chart of these places is called by: columns where it has any, else areas, else lines. */
export const kindOfPlaces = (places: readonly ChartSeriesPlace[]): ChartSeriesKind =>
  (["column", "area", "line"] as const).find((k) => places.some((x) => x.as === k)) ?? "line";

/** Where each series is drawn; null for a chart that is no column, line or area chart, or has two plots of one kind. */
export function placesOf(t: XmlTokens, read: ChartRead): ChartSeriesPlace[] | null {
  const plots = plotPlaces(t, read);
  if (plots === null) return null;
  return read.series.map((s) => plots[s.plot] ?? { as: "column", second: false });
}

const prefixOf = (t: XmlTokens, el: number): string => {
  const name = tagName(t, el);
  return name.slice(0, name.length - localName(name).length);
};

/** An element's text with the splices that lie in it. */
function textWith(t: XmlTokens, el: number, splices: readonly XmlSplice[]): string {
  const r = elementRange(t, el);
  return spliceXml(
    t.source.slice(r.from, r.to),
    splices.map((s) => ({ ...s, from: s.from - r.from, to: s.to - r.from })),
  );
}

/** What a first axis has and the second leaves out: its title and gridlines, and ends and steps set for other values. */
const FIRST_ONLY = ["title", "majorGridlines", "minorGridlines", "majorUnit", "minorUnit", "dispUnits", "extLst"];

/** The second axis like `el`, one of the first pair: `code` null for the categories', which is not drawn. */
function secondAxis(t: XmlTokens, el: number, ids: readonly [string, string], code: string | null): string {
  const p = prefixOf(t, el);
  const splices: XmlSplice[] = FIRST_ONLY.flatMap((k) => {
    const c = kid(t, el, k, CHART);
    return c === undefined ? [] : [{ ...elementRange(t, c), text: "" }];
  });
  const put = (locals: readonly string[], text: string): void => {
    const c = locals.map((k) => kid(t, el, k, CHART)).find((k) => k !== undefined);
    if (c !== undefined) splices.push({ ...elementRange(t, c), text });
  };
  put(["axId"], `<${p}axId val="${ids[0]}"/>`);
  put(["crossAx"], `<${p}crossAx val="${ids[1]}"/>`);
  put(["delete"], `<${p}delete val="${code === null ? 1 : 0}"/>`);
  if (code !== null) {
    put(["scaling"], `<${p}scaling><${p}orientation val="minMax"/></${p}scaling>`);
    put(["axPos"], `<${p}axPos val="r"/>`);
    put(["crosses", "crossesAt"], `<${p}crosses val="max"/>`);
    const format = kid(t, el, "numFmt", CHART);
    const linked = format === undefined || attr(t, format, "sourceLinked") !== "0";
    put(["numFmt"], `<${p}numFmt formatCode="${code}" sourceLinked="${linked ? 1 : 0}"/>`);
    put(["tickLblPos"], `<${p}tickLblPos val="nextTo"/>`);
  }
  return textWith(t, el, splices);
}

const NEW_PLOT: Readonly<Record<ChartSeriesKind, (p: string, sers: string, axes: string) => string>> = {
  area: (p, sers, axes) => `<${p}areaChart><${p}grouping val="standard"/><${p}varyColors val="0"/>${sers}${axes}</${p}areaChart>`,
  column: (p, sers, axes) =>
    `<${p}barChart><${p}barDir val="col"/><${p}grouping val="clustered"/><${p}varyColors val="0"/>${sers}<${p}gapWidth val="80"/>${axes}</${p}barChart>`,
  line: (p, sers, axes) =>
    `<${p}lineChart><${p}grouping val="standard"/><${p}varyColors val="0"/>${sers}<${p}marker val="1"/>${axes}</${p}lineChart>`,
};

/** The two pairs of axes: the first plot's, and the second's where the chart has one. */
interface Axes {
  readonly first: { readonly ids: readonly string[]; readonly els: readonly number[] };
  readonly second: { readonly ids: readonly string[]; readonly els: readonly number[] } | null;
  /** The end of the last axis, where new ones go. */
  readonly end: number;
}
function axesOf(t: XmlTokens, read: ChartRead, plots: readonly ChartSeriesPlace[]): Axes {
  const all = read.axes.map((a) => a.el);
  const pair = (ids: readonly string[]) => ({
    ids,
    els: ids.flatMap((id) => all.filter((el) => valOf(t, el, "axId") === id)),
  });
  const at = plots.findIndex((p) => p.second);
  return {
    first: pair(firstPair(t, read)),
    second: at < 0 ? null : pair(axisIds(t, read.plots[at]?.el ?? 0)),
    end: Math.max(...all.map((el) => elementRange(t, el).to)),
  };
}

/** Two ids none of the chart's axes has. */
function newIds(t: XmlTokens, read: ChartRead): [string, string] {
  const had = new Set(read.axes.map((a) => valOf(t, a.el, "axId")));
  const free = (from: number): number => (had.has(String(from)) ? free(from + 1) : from);
  const cat = free(500_000_003);
  return [String(cat), String(free(cat + 1))];
}

/** The label a series takes with it out of its plot: the plot's own, where it states none itself; "" for none. */
function labelsFrom(t: XmlTokens, plot: number, ser: number): XmlSplice[] {
  const all = kid(t, plot, "dLbls", CHART);
  if (all === undefined || kid(t, ser, "dLbls", CHART) !== undefined) return [];
  const data = childElements(t, ser).find((k) => ["trendline", "errBars", "cat", "val"].includes(localName(tagName(t, k))));
  const at = data === undefined ? (t.start[t.pair[ser] ?? ser] ?? 0) : elementRange(t, data).from;
  return [{ from: at, to: at, text: textWith(t, all, []) }];
}

const same = (a: ChartSeriesPlace | undefined, b: ChartSeriesPlace | undefined): boolean =>
  a !== undefined && b !== undefined && rank(a) === rank(b);

/** The new second pair of axes, drawn as the first is, for values in `code`; null for a chart with no first pair. */
function newPair(t: XmlTokens, read: ChartRead, axes: Axes, ids: readonly string[], code: string): string | null {
  const [cat, val] = [["category", "date"], ["value"]].map((kinds) =>
    axes.first.els.find((el) => read.axes.some((a) => a.el === el && kinds.includes(a.kind))),
  );
  if (cat === undefined || val === undefined) return null;
  const [c, v] = [ids[0] ?? "", ids[1] ?? ""];
  return `${secondAxis(t, val, [v, c], codeText(code))}${secondAxis(t, cat, [c, v], null)}`;
}

/**
 * The part's text without a plot whose series have all gone: an empty one leaves its axes, and an application draws
 * nothing on them. What then stands on the second axis alone goes to the first, whose ends were set for other values.
 */
export function withoutEmpty(xml: string): string {
  const r = tokenizeXml(xml);
  const read = r.ok ? readChart(r.tokens) : null;
  if (!r.ok || read === null || read.plots.every((_, k) => read.series.some((s) => s.plot === k))) return xml;
  const places = placesOf(r.tokens, read);
  if (places === null || !places.every((x) => x.second)) return places === null ? xml : placeSeries(xml, places);
  const placed = placeSeries(xml, places.map((x) => ({ ...x, second: false })));
  const again = tokenizeXml(placed);
  const axis = again.ok ? readChart(again.tokens).axes.find((a) => a.kind === "value") : undefined;
  return again.ok && axis !== undefined && (axis.min !== null || axis.max !== null) ? spliceXml(placed, endsSplices(again.tokens, axis.el, { min: null, max: null })) : placed;
}

/**
 * The part's text with each series, in the read's order, drawn where `want` says; at least one stands on the first
 * axis. The text as it is where each is drawn there now, or the chart is none of columns, lines and areas.
 */
export function placeSeries(xml: string, want: readonly ChartSeriesPlace[]): string {
  const r = tokenizeXml(xml);
  if (!r.ok) return xml;
  const t = r.tokens;
  const read = readChart(t);
  const plots = plotPlaces(t, read);
  const now = placesOf(t, read);
  if (plots === null || now === null) return xml;
  const moves = now.flatMap((x, i) => (same(x, want[i]) ? [] : [x, want[i]]));
  const emptied = read.plots.some((_, k) => !read.series.some((s) => s.plot === k));
  if (moves.length === 0 && !emptied) return xml;
  const p = prefixOf(t, t.root);
  const axes = axesOf(t, read, plots);
  const ids = axes.second?.ids ?? newIds(t, read);
  const stacked = read.plots.some((x, i) => plots[i]?.as === "column" && x.stack !== null);
  /** The series of a place, in their order, each as the plot there draws it. */
  const drawn = (x: ChartSeriesPlace): string =>
    read.series
      .flatMap((s, i) => {
        const [was, is] = [now[i], want[i]];
        if (was === undefined || is === undefined || !same(is, x)) return [];
        if (same(was, is)) return [textWith(t, s.el, [])];
        const own = is.second && !was.second ? labelFormatSplices(t, [s.el], s.values.formatCode ?? "General") : [];
        const look = was.as === is.as ? [] : asKind(t, s.el, is.as, stacked);
        return [textWith(t, s.el, [...own, ...look, ...labelsFrom(t, read.plots[s.plot]?.el ?? 0, s.el)])];
      })
      .join("");
  const splices: XmlSplice[] = [];
  read.plots.forEach((plot, k) => {
    const x = plots[k];
    const sers = read.series.flatMap((s) => (s.plot === k ? [s.el] : [])).toSorted((a, b) => a - b);
    const [head, last] = [sers[0], sers.at(-1)];
    const text = x === undefined ? "" : drawn(x);
    if (text === "") splices.push({ ...elementRange(t, plot.el), text: "" });
    else if (moves.some((y) => same(y, x)) && head !== undefined && last !== undefined)
      splices.push({ from: elementRange(t, head).from, to: elementRange(t, last).to, text });
  });
  const fresh = [...new Map(want.map((x) => [rank(x), x])).values()].filter((x) => !plots.some((y) => same(x, y)));
  for (const x of fresh.toSorted((a, b) => rank(a) - rank(b))) {
    const pair = (x.second ? ids : axes.first.ids).map((id) => `<${p}axId val="${id}"/>`).join("");
    const after = plots.findLastIndex((y) => rank(y) < rank(x));
    const at = after < 0 ? elementRange(t, read.plots[0]?.el ?? 0).from : elementRange(t, read.plots[after]?.el ?? 0).to;
    splices.push({ from: at, to: at, text: NEW_PLOT[x.as](p, drawn(x), pair) });
  }
  const second = want.findIndex((x) => x.second);
  if (second < 0) for (const el of axes.second?.els ?? []) splices.push({ ...elementRange(t, el), text: "" });
  else if (axes.second === null) {
    const pair = newPair(t, read, axes, ids, read.series[second]?.values.formatCode ?? "General");
    if (pair === null) return xml;
    splices.push({ from: axes.end, to: axes.end, text: pair });
  }
  const placed = spliceXml(xml, splices);
  return want.some((x) => x.as === "column") ? betweenPoints(placed) : placed;
}

/** The value axes crossing between the points: columns are cut in half at both ends of a chart whose axes cross on them. */
function betweenPoints(xml: string): string {
  const r = tokenizeXml(xml);
  if (!r.ok) return xml;
  const t = r.tokens;
  const splices = readChart(t).axes.flatMap((a): XmlSplice[] => {
    if (a.kind !== "value" || valOf(t, a.el, "crossBetween") === "between") return [];
    const had = kid(t, a.el, "crossBetween", CHART);
    const before = ["crosses", "crossesAt", "crossAx"].map((k) => kid(t, a.el, k, CHART)).find((k) => k !== undefined);
    const text = `<${prefixOf(t, a.el)}crossBetween val="between"/>`;
    if (had !== undefined) return [{ ...elementRange(t, had), text }];
    if (before === undefined) return [];
    const at = elementRange(t, before).to;
    return [{ from: at, to: at, text }];
  });
  return spliceXml(xml, splices);
}

const codeText = (code: string): string => code.replaceAll("&", "&amp;").replaceAll('"', "&quot;").replaceAll("<", "&lt;");
