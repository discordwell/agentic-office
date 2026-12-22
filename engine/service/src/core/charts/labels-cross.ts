// The labels at the points of a chart's lines, areas or slices that print over each other wherever a viewer puts its plot:
// two points can stand no farther apart than the frame, whole, sets them. So a pair named here is over each other for
// sure, and one that is only near is not named. Left out are series with a label of a point's own, which somebody
// placed, labels that show more than one thing, stacks, dates at uneven steps, and slices whose labels the viewer moves.
import { emsOf, nearFace } from "../fit/near.ts";
import { attr, bool, int, kid } from "../sml/xml.ts";
import { renderNumber } from "../sml/numfmt.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { floorOf } from "./floor.ts";
import { valueFormatsOf } from "./format.ts";
import type { Frame } from "./label-room.ts";
import type { ChartPlot, ChartRead, ChartSeries } from "./model.ts";
import { axisIds, CHART } from "./read.ts";
import { chartTextSizes } from "./text-sizes.ts";

/** Labels nearer than this share of their size, one above the other, cross; a figure is 0.64 of it tall. */
const NEAR = 0.45;
/** The share of the width between their middles in which two labels side by side run into each other. */
const RUN = 0.85;

interface Label {
  readonly series: number;
  readonly point: number;
  readonly text: string;
  /** The middle of what it stands at, in points. */
  readonly x: number;
  readonly y: number;
  readonly w: number;
  /** Where it stands at its point: labels of one place keep their points' distance. */
  readonly pos: string;
}

export interface Crossing {
  readonly on: "lines" | "areas" | "slices";
  /** Hundredths of a point. */
  readonly sz: number;
  /** Two labels that cross, and how many pairs do. */
  readonly pair: readonly [Label, Label];
  readonly pairs: number;
  /** Whether the pair are two series' at one point; else two points' of one series. */
  readonly across: boolean;
  /** Of two lines that never cross, with room for a label at each point, the upper's place among the series; else null. */
  readonly upper: number | null;
}

const valOf = (t: XmlTokens, el: number | undefined, name: string): string | undefined => {
  const k = el === undefined ? undefined : kid(t, el, name, CHART);
  return k === undefined ? undefined : (attr(t, k, "val") ?? "");
};

type Shows = "showVal" | "showCatName" | "showPercent";
const ALL = ["showVal", "showCatName", "showSerName", "showLegendKey", "showPercent"];

/** The one thing a series' labels show, and where; null where they show none, several, or leave one unsaid. */
function shownBy(t: XmlTokens, s: ChartSeries, plot: ChartPlot): { readonly shows: Shows; readonly pos: string | null } | null {
  const el = kid(t, s.el, "dLbls", CHART) ?? kid(t, plot.el, "dLbls", CHART);
  if (el === undefined || kid(t, el, "dLbl", CHART) !== undefined || valOf(t, el, "delete") !== undefined) return null;
  if (ALL.some((n) => n !== "showPercent" && kid(t, el, n, CHART) === undefined)) return null;
  const on = ALL.filter((n) => valOf(t, el, n) !== undefined && bool(valOf(t, el, n), true));
  const [shows] = on;
  return on.length === 1 && (shows === "showVal" || shows === "showCatName" || shows === "showPercent") ? { shows, pos: valOf(t, el, "dLblPos") ?? null } : null;
}

const num = (v: string | number | null | undefined): number | null => (typeof v === "number" ? v : null);
const sum = (vs: readonly (number | null)[]): number => vs.reduce<number>((a, v) => a + Math.abs(v ?? 0), 0);

/** The most points a category's middle can stand from the next one's; null where they stand at uneven steps. */
function stepOf(t: XmlTokens, read: ChartRead, frame: Frame): number | null {
  const [first] = read.series;
  const at = first?.categories.points.map(num) ?? [];
  const steps = at.slice(1).map((v, i) => (v ?? 0) - (at[i] ?? 0));
  if (steps.some((d) => Math.abs(d - (steps[0] ?? 0)) > 1e-9)) return null;
  const count = Math.max(...read.series.map((s) => s.values.count));
  const edge = read.axes.some((a) => a.kind === "value" && valOf(t, a.el, "crossBetween") === "midCat");
  return frame.w / Math.max(edge ? count - 1 : count, 1);
}

/** The pairs of `labels` that cross, those of one point first. */
function crossings(labels: readonly Label[], sz: number): (readonly [Label, Label])[] {
  const pt = sz / 100;
  const cross = (a: Label, b: Label): boolean => {
    if (a.pos !== b.pos || Math.abs(a.y - b.y) >= NEAR * pt) return false;
    // One figure printed on its like reads as one.
    if (a.text === b.text && Math.abs(a.x - b.x) + Math.abs(a.y - b.y) < 0.1 * pt) return false;
    const [left, right] = a.x <= b.x ? [a, b] : [b, a];
    const room = a.pos === "r" ? left.w : a.pos === "l" ? right.w : (a.w + b.w) / 2;
    return right.x - left.x < RUN * room;
  };
  const all = labels.flatMap((a, i) => labels.slice(i + 1).flatMap((b): (readonly [Label, Label])[] => (cross(a, b) ? [[a, b]] : [])));
  return all.toSorted(([a, b], [c, d]) => Number(a.point !== b.point) - Number(c.point !== d.point));
}

interface Text {
  readonly sz: number;
  readonly value: (n: number) => string;
}

const wide = (text: string, sz: number): number => (emsOf(text, nearFace("Calibri", false, false)) * sz) / 100;

/** The labels of a plot of lines or areas, at the points the whole frame would give them. */
function onScale(t: XmlTokens, read: ChartRead, plot: ChartPlot, frame: Frame, text: Text): Label[] {
  const mine = read.series.flatMap((s, series) => (read.plots[s.plot] === plot ? [{ s, series }] : []));
  const axis = read.axes.find((a) => a.kind === "value" && axisIds(t, plot.el).includes(valOf(t, a.el, "axId") ?? "-"));
  const values = mine.flatMap(({ s }) => s.values.points.map(num)).filter((v) => v !== null);
  const step = stepOf(t, read, frame);
  const span = values.length === 0 ? 0 : (axis?.max ?? Math.max(...values)) - floorOf(axis, values);
  if (step === null || span <= 0 || plot.stack !== null || kid(t, kid(t, axis?.el ?? plot.el, "scaling", CHART) ?? plot.el, "logBase", CHART) !== undefined) return [];
  return mine.flatMap(({ s, series }) => {
    const as = shownBy(t, s, plot);
    if (as?.shows !== "showVal") return [];
    return s.values.points.flatMap((v, point): Label[] => {
      if (typeof v !== "number") return [];
      const said = text.value(v);
      return [{ series, point, text: said, x: point * step, y: -(v / span) * frame.h, w: wide(said, text.sz), pos: as.pos ?? (plot.local === "lineChart" ? "r" : "ctr") }];
    });
  });
}

/** The labels of a pie's or a ring's slices, as far out as the frame has room; none where the viewer moves them apart. */
function onSlices(t: XmlTokens, read: ChartRead, plot: ChartPlot, frame: Frame, text: Text): Label[] {
  const s = read.series.find((x) => read.plots[x.plot] === plot);
  const as = s === undefined ? null : shownBy(t, s, plot);
  if (s === undefined || as === null || (plot.local === "pieChart" && (as.pos === null || as.pos === "bestFit"))) return [];
  const values = s.values.points.map(num);
  const all = sum(values);
  const from = int(valOf(t, plot.el, "firstSliceAng")) ?? 0;
  const said = (v: number, i: number): string => (as.shows === "showVal" ? text.value(v) : as.shows === "showPercent" ? `${Math.round((v / all) * 100)}%` : String(s.categories.points[i] ?? ""));
  return values.flatMap((v, i): Label[] => {
    if (v === null || v === 0) return [];
    const turn = ((from / 360 + (sum(values.slice(0, i)) + Math.abs(v) / 2) / all) * 2 * Math.PI) % (2 * Math.PI);
    const r = Math.min(frame.w, frame.h) / 2;
    const at = said(v, i);
    // Outside, a label stands off to its side of the circle: those of one quarter alone keep their points' distance.
    return [{ series: 0, point: i, text: at, x: r * Math.sin(turn), y: -r * Math.cos(turn), w: wide(at, text.sz), pos: `slice ${Math.floor(turn / (Math.PI / 2))}` }];
  });
}

/** What the axis, a legend at a side and the edges take from the frame's width at the most, in points. */
const SIDES = 110;
/** Of a plot's two lines the one that lies above the other all along, where labels above it and below the other stand clear. */
function upperOf(read: ChartRead, plot: ChartPlot, frame: Frame, labels: readonly Label[]): number | null {
  const [a, b, more] = read.series.flatMap((s, at) => (read.plots[s.plot] === plot ? [{ at, v: s.values.points.map(num) }] : []));
  if (a === undefined || b === undefined || more !== undefined || read.plots.length > 1) return null;
  const room = (frame.w - SIDES) / Math.max(a.v.length, 1);
  if (labels.some((l) => l.w > 0.9 * room)) return null;
  const over = (p: typeof a, q: typeof a): boolean => p.v.every((v, i) => (v ?? 0) >= (q.v[i] ?? 0));
  return over(a, b) ? a.at : over(b, a) ? b.at : null;
}

const ON = { lineChart: "lines", areaChart: "areas", pieChart: "slices", doughnutChart: "slices" } as const;
const isOn = (local: string): local is keyof typeof ON => Object.hasOwn(ON, local);

/** The labels of a chart's lines, areas or slices that print over each other in the frame; null for none for sure. */
export function labelsCross(t: XmlTokens, read: ChartRead, frame: Frame): Crossing | null {
  const sz = chartTextSizes(t, read).find((s) => s.part === "data labels")?.sz;
  if (sz === undefined) return null;
  const f = valueFormatsOf(t, read);
  const value = (n: number): string => {
    const r = renderNumber({ kind: "number", n }, f.labels ?? f.axis ?? f.own, read.date1904);
    return "shown" in r ? r.shown : String(n);
  };
  for (const plot of read.plots) {
    if (!isOn(plot.local)) continue;
    const on = ON[plot.local];
    const labels = (on === "slices" ? onSlices : onScale)(t, read, plot, frame, { sz, value });
    const all = crossings(labels, sz);
    const [pair] = all;
    if (pair !== undefined) return { on, sz, pair, pairs: all.length, across: pair[0].point === pair[1].point, upper: on === "lines" ? upperOf(read, plot, frame, labels) : null };
  }
  return null;
}
