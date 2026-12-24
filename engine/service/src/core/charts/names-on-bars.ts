// The names along a chart's axis that print on its own bars: they stand beside the axis, and a bar that goes below zero
// runs from there over the name of its place.
import { kid } from "../sml/xml.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { ChartAxis, ChartRead, ChartSeries } from "./model.ts";
import { axisIds, CHART, valOf } from "./read.ts";
import { categoryAxis, tickLabelsAt } from "./tick-labels.ts";

/** A bar that goes less than this share of the scale below zero is hardly seen under a name. */
const SEEN = 0.04;

/** Whether the axis across stands where the values are zero, with those below it on the side its names stand. */
function atZero(t: XmlTokens, across: ChartAxis, values: ChartAxis): boolean {
  const scaling = kid(t, values.el, "scaling", CHART);
  const turned = scaling !== undefined && valOf(t, scaling, "orientation") === "maxMin";
  const at = valOf(t, across.el, "crosses") ?? "autoZero";
  return at === "autoZero" && Number(valOf(t, across.el, "crossesAt") ?? 0) === 0 && !turned && (values.min === null || values.min < 0);
}

/** The series whose bars stand under the middle of a place, where its name is: all of a stack, or the one or two in the middle. */
const inTheMiddle = (side: readonly ChartSeries[], stacked: boolean): readonly ChartSeries[] =>
  stacked ? side : side.slice(Math.ceil(side.length / 2) - 1, Math.floor(side.length / 2) + 1);

/** The places whose names print on a bar of their own, by index; of a chart of one scale and one plot of bars. */
export function namesOnBars(t: XmlTokens, read: ChartRead): number[] {
  const axis = categoryAxis(read);
  const [scale, second] = read.axes.filter((a) => a.kind === "value");
  const [bars, other] = read.plots.filter((p) => p.local === "barChart");
  if (axis === undefined || scale === undefined || second !== undefined || bars === undefined || other !== undefined || bars.stack === "percent") return [];
  if (tickLabelsAt(t, axis.el) !== "nextTo" || !atZero(t, axis, scale) || !axisIds(t, bars.el).includes(valOf(t, axis.el, "axId") ?? "")) return [];
  const drawn = read.series.filter((s) => read.plots[s.plot] === bars);
  const all = drawn.flatMap((s) => s.values.points.filter((v) => typeof v === "number"));
  const least = SEEN * (Math.max(0, ...all) - Math.min(0, ...all));
  const below = inTheMiddle(drawn, bars.stack !== null).flatMap((s) => s.values.points.flatMap((v, i) => (typeof v === "number" && v < 0 && -v >= least ? [i] : [])));
  return [...new Set(below)].toSorted((a, b) => a - b);
}
