// The lines under a chart read back: its title, axis titles, categories, series, data labels, and its look. Its
// categories and values are read together once all its lines are known (chart-lists.ts).
import type { SeriesAsks } from "../chart-series-asks.ts";
import { parted, settingOf, unquoted } from "../chart-settings.ts";
import { chartLists, seriesLine } from "./chart-lists.ts";
import { chartWhole } from "./chart-rows.ts";
import type { Line } from "./new-lines.ts";
import { lineTail, SIZES_KEY, STACK_LINES, type PieceHead } from "./parse-line.ts";
import type { ChartNode, Known } from "./tree.ts";

const CHART_KEY = /^(categories|text size|(?:date|series|second (?:category|date|series)) axis title): ?(.*)$/u;

/** The colour of a chart's words. */
const INK = /^text colou?r: *(\S.*)$/u;
/** Where a chart's categories' names stand; any other `labels` line is none of its. */
const NAMES_AT = ["low", "high", "none", "next to axis"];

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
  firstAt: ChartNode["firstAt"];
  tickLabels: ChartNode["tickLabels"];
  ink: ChartNode["ink"];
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
  firstAt: null,
  tickLabels: null,
  ink: null,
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
  const label = /^label "(.*)" (\d+): ?(.*)$/u.exec(l.s);
  if (label !== null) {
    const [name, point, text] = [label[1] ?? "", Number(label[2]), label[3] ?? ""];
    chart.labels.push({ series: lineTail(name), point, text: lineTail(text), line: l.n });
    return true;
  }
  const ink = INK.exec(l.s.trim());
  if (ink !== null) {
    chart.ink = { text: ink[1] ?? "", line: l.n };
    return true;
  }
  const m = CHART_KEY.exec(l.s);
  if (m === null) return chartSetting(chart, l);
  const [key, value] = [m[1] ?? "", m[2] ?? ""];
  if (key === SIZES_KEY) chart.sizes = { text: value.trim(), line: l.n };
  else if (key === "categories") chart.categories = { typed: value, line: l.n };
  else chart.axes.push({ axis: key.replace(/ axis title$/u, ""), text: lineTail(value), line: l.n });
  return true;
}

/** The field of a chart each setting's value goes in as it stands. */
const FIELDS = {
  legend: "legend",
  gridlines: "gridlines",
  "data labels": "labelled",
  "value axis": "valueAxis",
  "second value axis": "secondAxis",
  "number format": "numberFormat",
  "first at": "firstAt",
} as const;

/** The words two lines of one thing set: the later line's, but the one with words where the other is the empty one the folder shows. */
export const worded = <T extends { readonly text: string }>(was: T | null, now: T): T => (was !== null && now.text === "" ? was : now);

/** Words a line may put in quotes, as a workbook's charts.md does; `none` stays, to take what the line names off. */
const bare = (s: string): string => lineTail(unquoted(s) ?? s.trim());

/**
 * Takes a line, or a part of the chart's own line, that sets something of the chart beside its data into its draft;
 * false for any other, and for its alternative text, which is its piece's.
 */
export function chartSetting(chart: ChartDraft, l: Line): boolean {
  const set = settingOf(l.s);
  if (set === null || set.key === "alt") return false;
  const { key, value } = set;
  const line = l.n;
  switch (key) {
    case "title":
      chart.title = worded(chart.title, { text: bare(value), line });
      return true;
    case "axes":
      for (const [i, text] of parted(value, " / ").entries()) {
        const axis = ["category", "value", "second value"][i];
        if (axis !== undefined) chart.axes.push({ axis, text: bare(text), line });
      }
      return true;
    case "category axis title":
    case "value axis title":
    case "second value axis title":
      chart.axes.push({ axis: key.replace(/ axis title$/u, ""), text: bare(value), line });
      return true;
    case "stacked":
      chart.stack = { stack: value === STACK_LINES.percent ? "percent" : "stacked", line };
      return true;
    case "labels":
      if (!NAMES_AT.includes(value)) return false;
      chart.tickLabels = { text: value, line };
      return true;
    default:
      chart[FIELDS[key]] = { text: value, line };
      return true;
  }
}

/** The alternative text a part of a chart's lines gives, `alt "Tins rose in May"`; null for any other. */
export function altIn(s: string): string | null {
  const set = settingOf(s);
  return set?.key === "alt" ? bare(set.value) : null;
}

/** A chart's kind right after the colon of its line, as a workbook's charts.md writes a chart. */
const COLON_KIND = /^(?:(?:clustered|stacked|100% stacked) )?(?:column|bar|line|pie|area|scatter)\b/u;

/** What a chart's own line says of it beside its kind and its box. */
export interface ChartOwn {
  /** The line without them. */
  readonly head: PieceHead;
  /** Its parts that set something of the chart, which no line the folder writes holds, so each is typed to be set. */
  readonly parts: readonly string[];
  /** The title a new chart's line has in quotes. */
  readonly title: string | null;
}

/** A chart's own line, `chart bar · data labels · first at top`, parted from what it sets of the chart. */
export function chartOwn(h: PieceHead): ChartOwn {
  const sets = (s: string): boolean => altIn(s) !== null || chartSetting(chartDraft(), { s: s.trim(), n: 0, depth: 0 });
  const named = h.kind === "chart" && h.label === "chart" && h.text !== null && COLON_KIND.test(h.text);
  const [first = "", ...own] = parted(h.label, " · ");
  const split = named || h.kind === "placeholder";
  const [words, ...more] = split && h.text !== null ? parted(h.text, " · ") : [];
  const all = [...own, ...more, ...h.facts];
  const rest = (parts: readonly string[]): string[] => parts.filter((s) => !sets(s));
  const label = [named ? `chart ${words ?? ""}` : first, ...rest(own)].join(" · ");
  const text = named ? null : words === undefined ? h.text : [words, ...rest(more)].join(" · ");
  return {
    head: { ...h, label, facts: [...(named ? rest(more) : []), ...rest(h.facts)], text },
    parts: all.filter(sets),
    title: h.anchor === null ? (/"([^"]+)"/u.exec(h.kind === "placeholder" ? (text ?? "") : label)?.[1] ?? null) : null,
  };
}

/** Sets what a chart's own line says, over the lines under it. */
export function ownSet(chart: ChartDraft, own: ChartOwn, n: number): void {
  if (own.title !== null && chart.title === null) chart.title = { text: lineTail(own.title), line: n };
  for (const s of own.parts) chartSetting(chart, { s: s.trim(), n, depth: 0 });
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
