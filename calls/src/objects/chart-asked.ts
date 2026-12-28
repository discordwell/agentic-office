// The edit of a chart read: the chart it names, and figures that fit together, or why it cannot be made. As in asked.ts
// every value is looked at here and nowhere after.
import type { RefusalReason } from "@agentic-office/contracts";
import type { Layout } from "../layout.ts";
import { chartsOn, type ChartAt } from "./charts.ts";
import type { Chart, ChartSeries } from "./types.ts";
import { no, record, UNHELD, type Given, type Read } from "./unread.ts";

export interface AskedChart {
  readonly k: "chart";
  readonly edit: number;
  readonly of: ChartAt;
  readonly title: string | null | undefined;
  readonly categories: readonly string[] | undefined;
  readonly series: readonly ChartSeries[] | undefined;
}
/** Whether two edits give one chart, drawn in two places, a different title or different figures. */
export const drawnTwice = (a: AskedChart, b: AskedChart): boolean =>
  a.of.part === b.of.part &&
  (["title", "categories", "series"] as const).some((k) => a[k] !== undefined && b[k] !== undefined && JSON.stringify(a[k]) !== JSON.stringify(b[k]));

type No = ReturnType<typeof no>;

const FORMS =
  "An edit of a chart is { chart, title?, categories?, series? } with the id that `read` gives it, `categories` a list of names and `series` a list of { name, values }, of a scatter { name, x, values }.";

const many = (n: number, one: string, more: string): string => `${n} ${n === 1 ? one : more}`;
const valuesSaid = (n: number): string => many(n, "value", "values");
const categoriesSaid = (n: number): string => many(n, "category", "categories");

const isPoints = (x: unknown): x is readonly (number | null)[] => Array.isArray(x) && x.every((v) => v === null || (typeof v === "number" && Number.isFinite(v)));

function seriesIn(given: unknown): Read<readonly ChartSeries[]> {
  if (!Array.isArray(given)) return no("edit_unread", FORMS);
  const out: ChartSeries[] = [];
  for (const [k, s] of (given as readonly unknown[]).entries()) {
    const { name, values, x, sizes, ...more } = record(s) ?? {};
    if (typeof name !== "string" || Object.keys(more).length > 0) return no("edit_unread", FORMS);
    if (/[\t\n\r]/u.test(name)) return no("text_unread", `The name of series ${k + 1} holds a line break or a tab, which the head of a column takes none of.`);
    if (!isPoints(values) || (x !== undefined && !isPoints(x)))
      return no("chart_unread", `The values of series ${k + 1}, "${name}", are a list of numbers, null where the chart is to draw none.`);
    out.push({ name, values, ...(x === undefined ? {} : { x }), ...(sizes === undefined ? {} : { sizes: isPoints(sizes) ? sizes : [] }) });
  }
  return { ok: true, value: out };
}

/** The same of a scatter, whose points stand at x values. */
function unfitX(chart: Chart, categories: readonly string[] | undefined, series: readonly ChartSeries[]): No | null {
  if (categories !== undefined) return no("chart_no_categories", `A ${chart.kind} chart has no categories: each of its \`series\` has \`x\`, a number for each of its values.`);
  const had = (s: ChartSeries): number => (chart.series.find((x) => x.name === s.name) ?? chart.series[0])?.x?.length ?? 0;
  const odd = series.find((s) => s.values.length === 0 || (s.x?.length ?? had(s)) !== s.values.length);
  const nowhere = series.find((s) => s.x?.includes(null) === true && !chart.series.some((c) => String(c.x) === String(s.x)));
  if (odd === undefined && nowhere !== undefined)
    return no("chart_unread", `A point of "${nowhere.name}" has null in \`x\`: give every point a number there, and null in \`values\` where the chart is to draw none.`);
  return odd === undefined ? null : no("chart_uneven", `"${odd.name}" has ${valuesSaid(odd.values.length)} and ${odd.x === undefined ? "no `x`" : `${odd.x.length} in \`x\``}: give it an x for each value.`);
}

/** Why the figures do not go together, or not into this chart; null where they do. */
function unfit({ chart }: ChartAt, categories: readonly string[] | undefined, series: readonly ChartSeries[] | undefined): No | null {
  if (categories === undefined && series === undefined) return null;
  if (chart.readOnly !== null)
    return no("chart_not_editable", `The chart ${chart.id} can be given no other figures: ${chart.readOnly}. Word changes them under "Edit Data"; its size and alt text can be changed by \`picture\`.`);
  if (categories?.length === 0 || series?.length === 0) return no("chart_empty", "A chart has one category and one series at least: to take it out, remove its line.");
  const sized = series?.find((s) => s.sizes !== undefined);
  if (sized !== undefined) return no("chart_no_sizes", `"${sized.name}" has \`sizes\`, which only a bubble chart draws, and this is a ${chart.kind} chart: leave them out.`);
  if (chart.series.some((s) => s.x !== undefined)) return unfitX(chart, categories, series ?? []);
  const n = (categories ?? chart.categories).length;
  if (series === undefined)
    return n === chart.categories.length
      ? null
      : no("chart_uneven", `The chart has ${valuesSaid(chart.categories.length)} in each series, and this gives it ${categoriesSaid(n)}: give \`series\` too, each with ${valuesSaid(n)}.`);
  const across = series.find((s) => s.x !== undefined);
  if (across !== undefined)
    return no("chart_no_x", `"${across.name}" has \`x\`, and a ${chart.kind} chart draws its values over \`categories\`: leave \`x\` out, and name the categories there.`);
  const odd = series.find((s) => s.values.length !== n);
  if (odd === undefined) return null;
  const has = `"${odd.name}" has ${valuesSaid(odd.values.length)} and ${categories === undefined ? "the chart" : "`categories`"} ${categoriesSaid(n)}`;
  return no("chart_uneven", `${has}: give it ${valuesSaid(n)}, null for none${categories === undefined ? ", or give `categories` too, a name for each value" : ""}.`);
}

/** Why the engine writes no figures that fit the chart, and what it does write. */
export function chartKeptSaid({ why, detail }: Extract<RefusalReason, { code: "chart_not_editable" }>): string {
  const said = `The chart cannot take these figures: ${detail}.`;
  switch (why) {
    case "formula":
      return `${said} Change in Word what that formula counts, or leave that series as it is.`;
    case "layout":
      return `${said} So it takes other values in \`series\`, as many as now and in the series it has, and no more, fewer or other categories or series.`;
    case "pie":
      return `${said} Give it one, or put a second chart beside it.`;
    case "names":
      return `${said} Give each a name that no other has, whatever its capitals.`;
    case "x":
      return `${said} Give every series the same \`x\`, with null in \`values\` where one has no point.`;
    case "cells":
      return `${said} Leave the values of that series as they are: the other series take other values, as many as now, and the categories other names.`;
    case "workbook":
      return `${said} Only a title can be given to it.`;
    default:
      return said;
  }
}

/** The edit `e`, which has a `chart`, read. */
export function chartAsked(edit: number, e: Given, layout: Layout): Read<AskedChart> {
  const { chart: id, title, categories, series, ...more } = e;
  if (typeof id !== "string" || Object.keys(more).length > 0 || Object.keys(e).length < 2) return no("edit_unread", FORMS);
  if (title !== undefined && title !== null && typeof title !== "string") return no("edit_unread", FORMS);
  if (categories !== undefined && !(Array.isArray(categories) && categories.every((c) => typeof c === "string"))) return no("edit_unread", FORMS);
  const names = categories as readonly string[] | undefined;
  const of = [...chartsOn(layout).values()].flat().find((c) => c.chart.id === id);
  if (of === undefined) return no("chart_unknown", `The file has no chart ${id}.`);
  const rows: Read<readonly ChartSeries[] | undefined> = series === undefined ? { ok: true, value: undefined } : seriesIn(series);
  if (!rows.ok) return rows;
  if ([title ?? "", ...(names ?? []), ...(rows.value ?? []).map((s) => s.name)].some((x) => UNHELD.test(x)))
    return no("text_unread", "A title or a name holds a character that no Word file can.");
  const not = unfit(of, names, rows.value);
  if (not !== null) return not;
  if (title !== undefined && of.read.ex) return no("chart_not_editable", `The chart ${id} can be given no other title: ${of.chart.readOnly ?? ""}.`);
  return { ok: true, value: { k: "chart", edit, of, title, categories: names, series: rows.value } };
}
