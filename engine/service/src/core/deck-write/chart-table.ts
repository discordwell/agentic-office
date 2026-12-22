// The table a chart draws after a chart_data op: its categories, and each series' name and points in the order the op
// leaves them in. What the op does not name stays: a series keeps its points by their place, a chart its categories.
import type { RefusalReason } from "@agentic-office/contracts";
import type { DeckChartOp, DeckChartSeriesAgain, DeckChartSeriesIn } from "@agentic-office/types";
import { categoryPoints, type ChartRead } from "../charts/index.ts";
import { generalText } from "../sml/index.ts";

export type DataOp = Extract<DeckChartOp, { op: "chart_data" }>;
export type Table = {
  /** null: those the chart has, which the op does not give. */
  readonly categories: readonly number[] | readonly string[] | null;
  readonly series: readonly Row[];
};
interface Row extends Omit<DeckChartSeriesIn, "name"> {
  /** null: the series keeps what it says of its name, or says none, as it did. */
  readonly name: string | null;
  /** The op gives it no values: its points, and its cells, stay as they are, and `values` counts them. */
  readonly stays?: true;
  /** The chart's series it is, from 0; null for a new one. */
  readonly from: number | null;
}

export const invalid = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

const nameOf = (r: ChartRead, i: number): string => r.series[i]?.name?.text ?? `series ${i + 1}`;
const pointText = (v: string | number | null): string =>
  v === null ? "" : typeof v === "number" ? generalText(v) : v;

/** How many points the table draws: one for each category given, else those of its longest series. */
const countOf = (t: Table): number => t.series.reduce((n, s) => Math.max(n, s.values.length), t.categories?.length ?? 0);

/** The table with an empty point for each that a series has fewer than the longest. */
function levelled(t: Table): Table {
  const n = countOf(t);
  return { ...t, series: t.series.map((s) => ({ ...s, values: Array.from({ length: n }, (_, k) => s.values[k] ?? null) })) };
}

/** The table with its series in the order the op names them, or the refusal where that is not each of them once. */
function ordered(table: Table, order: readonly string[], at: string): Table | RefusalReason {
  const left = [...table.series];
  const series = order.flatMap((n) => {
    const i = left.findIndex((s) => s.name === n);
    return i < 0 ? [] : left.splice(i, 1);
  });
  return series.length === order.length && left.length === 0
    ? { ...table, series }
    : invalid(
        `${at}.order`,
        `it names "${order.join('", "')}"`,
        `each series once: "${table.series.map((s) => s.name).join('", "')}"`,
      );
}

/** The chart's series at a place as it stands under the categories of the op, or the refusal for a new category. */
type Stays = (i: number) => Row | RefusalReason;

/** A series' values as the op gives them, a kept point the number the chart holds it at in `keptOf`, else in `own`. */
function valuesOf(read: ChartRead, s: DeckChartSeriesAgain, own: number): (number | null)[] {
  const held = read.series[s.keptOf ?? own]?.values.points ?? [];
  return s.values.map((v, k) => {
    const point = s.kept?.[k] ?? null;
    const n = point === null ? null : held[point];
    return typeof n === "number" ? n : v;
  });
}

/** The chart's own series at their places, each under the name the op gives it, or the refusal where some are not named. */
function inPlaces(op: DataOp, read: ChartRead, categories: Table["categories"], at: string): Table | RefusalReason {
  const names = read.series.map((_, i) => nameOf(read, i));
  return op.series.length === names.length && op.remove.length === 0 && op.order === undefined
    ? levelled({
        categories,
        series: op.series.map((s, i) => {
          const same = names.indexOf(s.name);
          return { name: s.name, values: valuesOf(read, s, same < 0 ? i : same), from: i };
        }),
      })
    : invalid(
        `${at}.inPlace`,
        `${op.series.length} series for the ${names.length} of the chart, or a remove or an order beside them`,
        `each of its series once, in its order: "${names.join('", "')}"`,
      );
}

/**
 * The series `after` lists, in its order: one of the chart's by its place, as the op gives it or else as it stands, a
 * new one by its name; or the refusal where one is listed twice, or a series the op gives not at all.
 */
function listed(op: DataOp, after: readonly (number | string)[], read: ChartRead, stays: Stays, at: string): Table["series"] | RefusalReason {
  const given = new Map(op.series.flatMap((s) => (s.keptOf === undefined ? [] : [[s.keptOf, s] as const])));
  const fresh = op.series.filter((s) => s.keptOf === undefined);
  const free = new Set(read.series.keys());
  const series: Row[] = [];
  for (const x of after) {
    if (typeof x === "string") {
      const k = fresh.findIndex((s) => s.name === x);
      series.push(...(k < 0 ? [] : fresh.splice(k, 1)).map((s) => ({ ...s, from: null })));
      continue;
    }
    const s = given.get(x);
    given.delete(x);
    if (!free.delete(x)) continue;
    const held = s === undefined ? stays(x) : { ...s, values: valuesOf(read, s, x), from: x };
    if ("code" in held) return held;
    series.push(held);
  }
  const whole = series.length === after.length && fresh.length + given.size + op.remove.length === 0 && op.order === undefined;
  return whole
    ? series
    : invalid(`${at}.after`, `it lists ${after.join(", ")}`, `each series the chart then holds once, one of its ${read.series.length} by its place from 0, a new one by its name, and no remove or order`);
}

/** Where each category of `cats` stood in `was`, -1 for a new one: those of one text, as two years' Q1, each in turn. */
function placesIn(was: readonly string[], cats: readonly string[]): number[] {
  const left = new Map<string, number[]>();
  for (const [j, c] of was.entries()) left.set(c, [...(left.get(c) ?? []), j]);
  return cats.map((c) => left.get(c)?.shift() ?? -1);
}

/**
 * The chart's table after the op, or the refusal: in the op's order, else kept series in theirs, then new ones. Where
 * the op gives no categories each series the op leaves keeps its points, whatever the chart states of its categories.
 */
export function tableAfter(op: DataOp, read: ChartRead, index: number): Table | RefusalReason {
  const table = tableOf(op, read, index);
  if ("code" in table) return table;
  const same = (s: Row): boolean => {
    if (s.from === null) return false;
    return s.name === nameOf(read, s.from) || s.name === (read.series[s.from]?.name?.text ?? "");
  };
  return { ...table, series: table.series.map((s) => (same(s) ? { ...s, name: null } : s)) };
}

function tableOf(op: DataOp, read: ChartRead, index: number): Table | RefusalReason {
  const had = read.series[0]?.categories;
  const was = (had?.points ?? []).map(pointText);
  const drawn = read.series.reduce((n, s) => Math.max(n, s.values.points.length), was.length);
  const places = op.categories === undefined ? Array.from({ length: drawn }, (_, j) => j) : placesIn(was, op.categories);
  const at = `ops[${index}]`;
  const names = read.series.map((_, i) => nameOf(read, i));
  const unknown = op.remove.filter((n) => !names.includes(n));
  if (unknown.length > 0)
    return invalid(
      `${at}.remove`,
      `no series "${unknown.join('", "')}"`,
      `one of: "${names.join('", "')}"`,
    );
  for (const s of op.series)
    if (s.values.length !== places.length && (was.length > 0 || op.categories !== undefined))
      return invalid(
        `${at}.series`,
        `"${s.name}" has ${s.values.length} values for ${places.length} categories`,
        `one value per category, in order: ${(op.categories ?? was).join(", ")}`,
      );
  const points = op.categories === undefined ? null : categoryPoints(had, op.categories, read.date1904);
  if (op.inPlace === true) return inPlaces(op, read, points, at);
  const stays: Stays = (i) => {
    const fresh = places.indexOf(-1);
    const held = places.map((j) => read.series[i]?.values.points[j] ?? null);
    const values = held.map((v) => (typeof v === "number" ? v : null));
    const as = op.categories === undefined ? { stays: true as const } : {};
    return fresh < 0
      ? { name: nameOf(read, i), values, from: i, ...as }
      : invalid(
          `${at}.series`,
          `"${nameOf(read, i)}" has no value for the new category "${op.categories?.[fresh] ?? ""}"`,
          `"${nameOf(read, i)}" in series with one value per category`,
        );
  };
  if (op.after !== undefined) {
    const all = listed(op, op.after, read, stays, at);
    return "code" in all ? all : levelled({ categories: points, series: all });
  }
  const sent = new Map(op.series.map((s) => [s.name, s]));
  const series: Row[] = [];
  for (const [i, name] of names.entries()) {
    if (op.remove.includes(name)) continue;
    const given = sent.get(name);
    if (given !== undefined) {
      series.push({ ...given, values: valuesOf(read, given, i), from: i });
      continue;
    }
    const held = stays(i);
    if ("code" in held) return held;
    series.push(held);
  }
  for (const s of op.series) if (!names.includes(s.name)) series.push({ ...s, from: null });
  const table = levelled({ categories: points, series });
  return op.order === undefined ? table : ordered(table, op.order, at);
}
