// The values a chart draws cut off, as they lie past a fixed end of the scale they are drawn on: bars, lines and areas,
// each plot against its own value axis, a stack by what it comes to.
import type { XmlTokens } from "../xml/tokenize.ts";
import { attr, kid } from "../sml/xml.ts";
import type { ChartAxis, ChartPlot, ChartRead, ChartSeries } from "./model.ts";
import { axisIds, CHART } from "./read.ts";

export interface PastEnd {
  readonly end: "max" | "min";
  /** Where the scale ends. */
  readonly at: number;
  readonly count: number;
  /** The value farthest past it, and its place among the categories. */
  readonly far: number;
  readonly point: number;
  /** Whether it is what a stack comes to, not one value. */
  readonly stacked: boolean;
}

interface Height {
  readonly v: number;
  readonly point: number;
  readonly stacked: boolean;
}

type Points = readonly (string | number | null)[];

const DRAWN = /^(?:bar|line|area)(?:3D)?Chart$/u;
/** A value past the end by less than this share of the end, or of the scale where that is known, looks to reach it. */
const REACHES = 0.05;

/** What a plot draws: each value and its place, or, stacked, what each place comes to above 0 and below it. */
function heights(plot: ChartPlot, series: readonly Points[]): Height[] {
  const all = series.flatMap((points) => points.flatMap((v, point): Height[] => (typeof v === "number" ? [{ v, point, stacked: false }] : [])));
  if (plot.stack === null) return all;
  const sums = (sign: 1 | -1): Height[] =>
    [...Map.groupBy(all.filter((x) => x.v * sign > 0), (x) => x.point)].map(([point, xs]) => ({ v: xs.reduce((a, x) => a + x.v, 0), point, stacked: true }));
  return [...sums(1), ...sums(-1)];
}

function past(axis: ChartAxis, drawn: readonly Height[]): PastEnd[] {
  const { min, max } = axis;
  const near = REACHES * (min !== null && max !== null ? max - min : Math.abs(max ?? min ?? 0));
  const of = (end: "max" | "min", at: number | null, over: (v: number) => number): PastEnd[] => {
    const out = at === null ? [] : drawn.filter((x) => over(x.v) > near).toSorted((a, b) => over(b.v) - over(a.v));
    const [far] = out;
    return at === null || far === undefined ? [] : [{ end, at, count: out.length, far: far.v, point: far.point, stacked: far.stacked }];
  };
  return [...of("max", max, (v) => v - (max ?? v)), ...of("min", min, (v) => (min ?? v) - v)];
}

/** The ends of a chart's scales that cut values off; `held`: the values a series draws. */
export function pastEnds(t: XmlTokens, read: ChartRead, held: (s: ChartSeries) => Points): PastEnd[] {
  return read.axes.flatMap((axis) => {
    const id = kid(t, axis.el, "axId", CHART);
    if (axis.kind !== "value" || id === undefined || (axis.min === null && axis.max === null)) return [];
    const plots = read.plots.filter((p) => axisIds(t, p.el).includes(attr(t, id, "val") ?? ""));
    if (!plots.every((p) => DRAWN.test(p.local) && p.stack !== "percent")) return [];
    return past(axis, plots.flatMap((p) => heights(p, read.series.filter((s) => read.plots[s.plot] === p).map(held))));
  });
}
