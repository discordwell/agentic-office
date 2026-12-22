// The lines under a chart read back: its title, axis titles, categories, series, data labels, and its look. Its
// categories and values are read together once all its lines are known (chart-lists.ts).
import type { ChartStack } from "@agentic-office/types";
import type { SeriesAsks } from "../chart-series-asks.ts";
import { settingOf } from "../chart-settings.ts";
import { chartLists, seriesLine } from "./chart-lists.ts";
import { chartWhole } from "./chart-rows.ts";
import type { Line } from "./new-lines.ts";
import { lineTail, SIZES_KEY, STACK_LINES } from "./parse-line.ts";
import type { ChartNode, Known } from "./tree.ts";

const CHART_KEY = /^(categories|text size|(?:date|series) axis title): ?(.*)$/u;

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
  secondAxis: ChartNode["secondAxis"];
  gridlines: ChartNode["gridlines"];
  labelled: ChartNode["labelled"];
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
  secondAxis: null,
  gridlines: null,
  labelled: null,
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
  if (m === null) return setLine(chart, l);
  const [key, value] = [m[1] ?? "", m[2] ?? ""];
  if (key === SIZES_KEY) chart.sizes = { text: value.trim(), line: l.n };
  else if (key === "categories") chart.categories = { typed: value, line: l.n };
  else chart.axes.push({ axis: key.replace(/ axis title$/u, ""), text: lineTail(value), line: l.n });
  return true;
}

/** The field of a chart each setting's value goes in; a title's and an axis title's words are read on their own. */
const FIELDS = {
  legend: "legend",
  gridlines: "gridlines",
  "data labels": "labelled",
  "value axis": "valueAxis",
  "second value axis": "secondAxis",
  "number format": "numberFormat",
} as const;

/** Words a line may put in quotes, as a workbook's charts.md does. */
const unquoted = (s: string): string => /^"([^"]*)"$/u.exec(s)?.[1] ?? s;

/** Takes a line that sets something of the chart beside its data into its draft; false for any other. */
function setLine(chart: ChartDraft, l: Line): boolean {
  const axes = /^axes:? (.+)$/iu.exec(l.s)?.[1]?.split(" / ");
  if (axes !== undefined) {
    ["category", "value", "second value"].forEach((axis, i) => {
      const text = axes[i]?.trim();
      if (text !== undefined) chart.axes.push({ axis, text: lineTail(unquoted(text)), line: l.n });
    });
    return true;
  }
  const set = settingOf(l.s);
  if (set === null) return false;
  const { key, value } = set;
  if (key === "title") chart.title = { text: lineTail(value), line: l.n };
  else if (key === "category axis title" || key === "value axis title" || key === "second value axis title")
    chart.axes.push({ axis: key.replace(/ axis title$/u, ""), text: lineTail(unquoted(value)), line: l.n });
  else chart[FIELDS[key]] = { text: value, line: l.n };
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
