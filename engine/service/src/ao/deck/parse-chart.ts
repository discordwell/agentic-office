// The lines under a chart read back: its title, axis titles, categories, series, data labels, and its look. Its
// categories and values are read together once all its lines are known (chart-lists.ts).
import type { ChartStack } from "@agentic-office/types";
import type { SeriesAsks } from "../chart-series-asks.ts";
import { chartLists, seriesLine } from "./chart-lists.ts";
import { chartWhole } from "./chart-rows.ts";
import type { Line } from "./new-lines.ts";
import { AXIS_KEY, FORMAT_KEY, lineTail, SIZES_KEY, STACK_LINES } from "./parse-line.ts";
import type { ChartNode, Known } from "./tree.ts";

const CHART_KEY =
  /^(title|categories|legend|text size|number format|value axis|(?:category|second value|value|date|series) axis title): ?(.*)$/u;

/** Where a chart's categories' names stand; any other `labels` line is none of its. */
const LABELS = /^labels:? *(low|high|none|next to axis)$/u;

interface Typed {
  readonly typed: string;
  readonly line: number;
}

/** A chart as its lines are read, its categories and values as typed. */
export interface ChartDraft {
  title: ChartNode["title"];
  axes: { axis: string; text: string; line: number }[];
  categories: Typed | null;
  series: (Typed & { readonly name: string; readonly colour: string | null; readonly asks: SeriesAsks })[];
  labels: ChartNode["labels"][number][];
  legend: ChartNode["legend"];
  sizes: ChartNode["sizes"];
  numberFormat: ChartNode["numberFormat"];
  valueAxis: ChartNode["valueAxis"];
  tickLabels: ChartNode["tickLabels"];
  stack: ChartNode["stack"];
  more: boolean;
}

export const chartDraft = (): ChartDraft => ({
  title: null,
  axes: [],
  categories: null,
  series: [],
  labels: [],
  legend: null,
  sizes: null,
  numberFormat: null,
  valueAxis: null,
  tickLabels: null,
  stack: null,
  more: false,
});

/** Takes a line of a chart into its draft; false for a line that is none of a chart's. */
export function chartLine(chart: ChartDraft, l: Line): boolean {
  const series = seriesLine(l.s);
  if (series !== null) {
    chart.series.push({ ...series, name: lineTail(series.name), line: l.n });
    return true;
  }
  if (/^and \d+ more series/u.test(l.s)) {
    chart.more = true;
    return true;
  }
  const stack = (Object.keys(STACK_LINES) as ChartStack[]).find(
    (k) => STACK_LINES[k] === l.s.trim(),
  );
  if (stack !== undefined) {
    chart.stack = { stack, line: l.n };
    return true;
  }
  const label = /^label "(.*)" (\d+): ?(.*)$/u.exec(l.s);
  if (label !== null) {
    const [name, point, text] = [label[1] ?? "", Number(label[2]), label[3] ?? ""];
    chart.labels.push({ series: lineTail(name), point, text: lineTail(text), line: l.n });
    return true;
  }
  const names = LABELS.exec(l.s.trim());
  if (names !== null) {
    chart.tickLabels = { text: names[1] ?? "", line: l.n };
    return true;
  }
  const m = CHART_KEY.exec(l.s);
  if (m === null) return false;
  const [key, value] = [m[1] ?? "", m[2] ?? ""];
  if (key === "title") chart.title = { text: lineTail(value), line: l.n };
  else if (key === "legend") chart.legend = { text: value.trim(), line: l.n };
  else if (key === SIZES_KEY) chart.sizes = { text: value.trim(), line: l.n };
  else if (key === FORMAT_KEY) chart.numberFormat = { text: value.trim(), line: l.n };
  else if (key === AXIS_KEY) chart.valueAxis = { text: value.trim(), line: l.n };
  else if (key === "categories") chart.categories = { typed: value, line: l.n };
  else if (key.endsWith("axis title"))
    chart.axes.push({ axis: key.replace(/ axis title$/u, ""), text: lineTail(value), line: l.n });
  return true;
}

/** The chart its lines give, a long one with all its points; null where they give none of its data and no title. */
export function chartOf(c: ChartDraft, known: Known, anchor: string | null): ChartNode | null {
  if (c.categories === null && c.series.length === 0 && c.title === null) return null;
  const read = chartLists(c.categories?.typed ?? null, c.series.map((s) => s.typed), known.lists);
  const rows = anchor === null ? undefined : known.rows?.get(anchor);
  const shown: ChartNode = {
    ...c,
    categories:
      c.categories === null || read.categories === null ? null : { ...read.categories, line: c.categories.line },
    series: c.series.map(({ name, colour, asks, line }, i) => ({
      name,
      colour,
      asks,
      line,
      ...(read.series[i] ?? { values: [], cut: false }),
    })),
  };
  return rows === undefined || anchor === null ? shown : chartWhole(shown, anchor, rows);
}
