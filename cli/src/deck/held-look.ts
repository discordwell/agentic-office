// A chart's look the save wrote, against its lines in the file read back: each size the op set, to the hundredth of
// a point, each series' colour, as the chart's lines name them now, its value axis's ends, its stacking, its
// legend's side, where its categories' names stand, its words' colour, and the number format a data op set.
import {
  allPieces,
  asksWords,
  endsOf,
  GRIDLINES,
  labelsAsked,
  legendWords,
  plainOf,
  STACK_LINES,
  type ChartNode,
  type SeriesNode,
  type SlideDoc,
} from "@agentic-office/service/ao/deck";
import type { Change } from "./change.ts";
import { chartKindOf, sizesOf } from "./diff-chart-look.ts";

const listOf = (x: unknown): readonly unknown[] =>
  Array.isArray(x) ? x.map((e: unknown) => e) : [];

function field(x: unknown, k: string): unknown {
  if (typeof x !== "object" || x === null) return undefined;
  const hit: unknown = Object.entries(x).find(([n]) => n === k)?.[1];
  return hit;
}

/** Whether the ends an op set, `asked`, are not those of the chart's line; false for an op that sets none. */
function offEnds(asked: unknown, line: ChartNode["valueAxis"]): boolean {
  const has = endsOf(line?.text ?? "auto to auto");
  return asked !== undefined && (typeof has === "string" || has.min !== field(asked, "min") || has.max !== field(asked, "max"));
}

/** What a chart's lines say of the titles, gridlines, second axis and labels an op set, where one is not as it asked. */
function dressUnheld(chart: ChartNode, op: Record<string, unknown>): string[] {
  const { dress } = op;
  const said = (off: boolean, what: string): string[] => (off ? [what] : []);
  const title = field(dress, "title");
  const titles = field(dress, "axisTitles");
  const grid = field(dress, "gridlines");
  const shown = labelsAsked(chart.labelled !== null, chart.series);
  const has = (axis: string): string | null => chart.axes.find((a) => a.axis === axis)?.text ?? null;
  return [
    ...said(title !== undefined && title !== (plainOf(chart.title?.text ?? "") || null), `title: ${chart.title?.text ?? ""}`),
    ...(["category", "value", "second"] as const).flatMap((k) => {
      const [asked, now] = [field(titles, k), has(k === "second" ? "second value" : k)];
      return said(asked !== undefined && asked !== (now === null ? null : plainOf(now)), `${k} axis title: ${now ?? "none"}`);
    }),
    ...said(grid !== undefined && grid !== (chart.gridlines?.text ?? GRIDLINES[0]), `gridlines: ${chart.gridlines?.text ?? GRIDLINES[0]}`),
    ...said(field(dress, "firstAt") !== undefined && field(dress, "firstAt") !== chart.firstAt?.text, `first at ${chart.firstAt?.text ?? "neither end"}`),
    ...said(offEnds(field(dress, "secondEnds"), chart.secondAxis), `second value axis: ${chart.secondAxis?.text ?? "auto to auto"}`),
    ...listOf(op.seriesLabels).flatMap((l) => {
      const i = chart.series.findIndex((s) => s === seriesOf(chart, l));
      return said(shown[i] !== field(l, "shown"), `series "${String(field(l, "series"))}" ${shown[i] === true ? "labelled" : "without labels"}`);
    }),
  ];
}

/** The chart's series an op's line names: the one at the place it gives, else the first of its name. */
function seriesOf(chart: ChartNode, line: unknown): SeriesNode | undefined {
  const at = field(line, "at");
  const is = (s: SeriesNode | undefined): boolean => s !== undefined && plainOf(s.name) === field(line, "series");
  const placed = typeof at === "number" ? chart.series[at] : undefined;
  return is(placed) ? placed : chart.series.find(is);
}

/** Whether a change is a chart's look op. */
export const isChartLook = (c: Change): boolean => c.tool === "deck.chart" && "sizes" in c.op;

/** null when the file holds each size and colour the op set; else what the chart's lines hold there. */
export function chartLookUnheld(disk: SlideDoc, c: Change): string | null {
  const piece = allPieces(disk.pieces).find((p) => p.anchor === c.op.chart);
  if (piece?.chart == null) return "no chart";
  const { chart } = piece;
  const kind = chartKindOf(piece) ?? "column";
  const now = sizesOf(chart.sizes?.text ?? "");
  const sizes = "bad" in now ? new Map<string, number>() : now;
  const asked = listOf(c.op.sizes).map((s) => ({ part: String(field(s, "part")), pt: field(s, "pt") }));
  const named = new Set(asked.map((s) => s.part));
  const offSize = asked.some(({ part, pt }) => {
    const has =
      part === "all" ? [...sizes].flatMap(([p, v]) => (named.has(p) ? [] : [v])) : [sizes.get(part)];
    return has.some((v) => typeof pt !== "number" || v === undefined || Math.abs(v - pt) > 0.005);
  });
  const offColour = listOf(c.op.seriesColours).some((s) => {
    const series = seriesOf(chart, s);
    return series?.colour?.toUpperCase() !== String(field(s, "colour")).toUpperCase();
  });
  const offPlace = listOf(c.op.seriesPlaces).some((s) => {
    const series = seriesOf(chart, s);
    return (series?.asks.as ?? kind) !== field(s, "as") || (series?.asks.second === true) !== field(s, "second");
  });
  const axis: unknown = c.op.valueAxis;
  const offAxis = offEnds(axis, chart.valueAxis);
  const stack: unknown = c.op.stack;
  const offStack = stack !== undefined && stack !== (chart.stack?.stack ?? null);
  const legend: unknown = c.op.legend;
  const offLegend =
    legend !== undefined && (typeof legend === "string" ? legendWords(legend) : null) !== (chart.legend?.text ?? null);
  const names: unknown = c.op.tickLabels;
  const offNames = names !== undefined && names !== (chart.tickLabels?.text ?? "nextTo");
  const ink: unknown = c.op.textColour;
  const plain = (x: string): string => (x === "dk1" ? "tx1" : x);
  const offInk = typeof ink === "string" && plain(ink) !== (chart.ink?.text ?? "tx1");
  const dress = dressUnheld(chart, c.op);
  if (!offSize && !offColour && !offPlace && !offAxis && !offStack && !offLegend && !offNames && !offInk && dress.length === 0) return null;
  return [
    ...dress,
    `text size: ${chart.sizes?.text ?? ""}`,
    ...chart.series.map((x) => `series "${x.name}"${asksWords(kind, x.asks).map((w) => ` · ${w}`).join("")} · colour ${x.colour ?? "none named"}`),
    ...(axis === undefined ? [] : [`value axis: ${chart.valueAxis?.text ?? "auto to auto"}`]),
    ...(stack === undefined
      ? []
      : [chart.stack === null ? "side by side" : STACK_LINES[chart.stack.stack]]),
    ...(names === undefined ? [] : [`labels: ${chart.tickLabels?.text ?? "next to axis"}`]),
    ...(ink === undefined ? [] : [`text colour: ${chart.ink?.text ?? "tx1"}`]),
    ...(legend === undefined ? [] : [`legend: ${chart.legend?.text ?? "none"}`]),
  ].join("; ");
}

/** null unless the change sets a chart's number format the file does not draw it in; else its line now. */
export function formatUnheld(disk: SlideDoc, c: Change): string | null {
  const code = c.op.numberFormat;
  if (c.tool !== "deck.chart" || typeof c.op.chart !== "string" || typeof code !== "string")
    return null;
  const chart = allPieces(disk.pieces).find((p) => p.anchor === c.op.chart)?.chart ?? null;
  const now = chart?.numberFormat?.text ?? "General";
  return now === code ? null : `number format: ${now}`;
}
