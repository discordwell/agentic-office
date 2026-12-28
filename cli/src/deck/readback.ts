// A chart's values read back after a save: a series the save wrote is drawn by the chart's own number format, so a
// value written as `84%` may be drawn otherwise when the chart keeps whole numbers, and one written bare may be drawn
// with a sign. Each written series whose drawn values do not read as the values written, both read in the chart's
// code, or carry other signs than the agent wrote (a format the save sets may add one), is named with the chart's
// number format and the line that sets it; so is a new chart's, and a series whose bare figures a format of hundredths
// draws a hundredfold.
import {
  allPieces,
  chartNumber,
  EMPTY_POINT,
  formatsOf,
  oneLine,
  plainOf,
  parseSlide,
  type ChartNode,
  rowsOf,
  type PieceNode,
  type SlideDoc,
} from "@agentic-office/service/ao/deck";
import { CHART_POINTS } from "@agentic-office/contracts";
import type { Change } from "@agentic-office/deck/change";
import { hundredths, isPercent, valueIn } from "@agentic-office/deck/chart-points";
import { knownOf, type DeckBase, type Layout } from "@agentic-office/deck/folder";

const near = (a: number | null | undefined, b: number | null | undefined): boolean =>
  a === b ||
  (typeof a === "number" && typeof b === "number" && Math.abs(a - b) <= Math.abs(b) * 1e-6 + 1e-9);

/** The signs a value is drawn or written with, in order: `$1,200` and `1200 $` both "$". */
const signs = (v: string): string =>
  [...v]
    .filter((x) => "%$€£¥".includes(x))
    .sort()
    .join("");

/**
 * Where each chart a save wrote keeps its points, read from the file after the save: its own workbook, which then
 * holds what was written unless the chart's ⚑ line says where they differ, or a linked workbook the save left alone.
 */
export function chartBooks(written: readonly Change[], layout: Layout): string[] {
  // A chart's look (its sizes and colours) writes none of its points.
  const charts = new Set(
    written.flatMap((c) =>
      c.tool === "deck.chart" && typeof c.op.chart === "string" && !("sizes" in c.op)
        ? [c.op.chart]
        : [],
    ),
  );
  return [...charts].flatMap((a) => {
    const from = layout.charts.get(a);
    const s = layout.base.slides.find((x) => layout.files.get(x.file)?.text.includes(`{${a}}`));
    const differs =
      s !== undefined &&
      /⚑ its points differ from its own workbook/u.test(layout.files.get(s.file)?.text ?? "");
    if (from === "embedded")
      return [
        differs
          ? `- {${a}}: its points differ from its own workbook (its ⚑ line says where)`
          : `- {${a}}: its own workbook holds the points written too`,
      ];
    return from === "linked"
      ? [`- {${a}}: its points come from a linked workbook, which the save left as it was`]
      : [];
  });
}

/**
 * Each chart whose categories' names the save put at the low end, as its values first went below zero, where the
 * agent's lines name no place for them.
 */
export function namesMoved(written: readonly Change[], layout: Layout, mine: ReadonlyMap<string, string>): string[] {
  const known = knownOf(layout.base);
  return written.flatMap((c) => {
    const s = layout.base.slides.find((x) => x.anchor === c.slide);
    if (c.tool !== "deck.chart" || typeof c.op.chart !== "string" || !Array.isArray(c.op.series) || s === undefined) return [];
    const [now, typed] = [layout.files.get(s.file)?.text, mine.get(c.at.file)].map((t) =>
      chartIn(parseSlide(t ?? "", known), String(c.op.chart)),
    );
    return now?.tickLabels?.text === "low" && typed != null && typed.tickLabels === null
      ? [`- {${c.op.chart}}: with a value below zero, its categories' names now stand at the low end, clear of its bars: \`labels: low\``]
      : [];
  });
}

const chartIn = (doc: SlideDoc, anchor: string): ChartNode | null =>
  allPieces(doc.pieces).find((p) => p.anchor === anchor)?.chart ?? null;

/** The chart's number format and the line that sets it, as the folder now holds them. */
function formatWords(file: string, chart: ChartNode): string {
  const f = chart.numberFormat;
  return f === null
    ? "in the chart's number format General: a `number format:` line under its series sets another"
    : `in the chart's number format ${f.text}: its \`number format:\` line, ${file} line ${f.line}, sets it`;
}

/** A chart as the agent's lines have it beside the chart the file now holds. */
interface Beside {
  readonly file: string;
  readonly anchor: string;
  readonly now: ChartNode;
  readonly typed: ChartNode | null;
  /** Its number format is the agent's own, or a new chart's: a sign it adds is not named, a sign written and not drawn is. */
  readonly asked: boolean;
}

/** A bare figure in a format of hundredths: `40` is drawn 4000%, where 2 may well be 200%. */
const HUNDREDFOLD = 2;
const stretched = (v: string, code: string | null): boolean => {
  const n = code !== null && isPercent(code) ? chartNumber(v) : null;
  return n != null && !n.percent && Math.abs(n.n) > HUNDREDFOLD;
};

/**
 * What a series' values, `typed`, are drawn as where that does not read as what was typed, each read in the code the
 * chart now draws in, as a reader of both lines reads them; null where every one does. A point that keeps its number
 * was not written, and one past those a line shows is not read here. Of a long series, its first few points that differ.
 */
function drawnOtherwise(b: Beside, name: string, typed: readonly string[], kept: readonly (number | null)[] = []): string | null {
  const drawn = b.now.series.find((x) => plainOf(x.name) === name);
  if (drawn === undefined) return null;
  const pct = hundredths(b.now, drawn);
  const code = b.now.numberFormat === null ? null : formatsOf(b.now.numberFormat.text).own;
  const large = (v: string, i: number): boolean => stretched(v, code) && (drawn.values[i] ?? "").includes("%");
  const holds = (v: string, i: number): boolean => {
    const now = drawn.values[i] ?? "";
    if (v === now || (kept[i] ?? null) !== null) return true;
    const signed = b.asked ? [...signs(v)].every((x) => signs(now).includes(x)) : signs(v) === signs(now);
    return signed && !large(v, i) && near(valueIn(code, now, pct), valueIn(code, v, pct));
  };
  const off = typed.flatMap((v, i) => (holds(v, i) ? [] : [i]));
  if (off.length === 0) return null;
  const long = typed.length > CHART_POINTS;
  const said = long ? off.slice(0, 3) : [...typed.keys()];
  const list = (xs: readonly string[]): string => said.map((i) => xs[i] ?? "").join(" · ");
  const where = long ? ` at ${said.map((i) => b.now.categories?.list[i] ?? "").join(", ")}` : "";
  const hundredfold = typed.some(large) ? "; in a % format a value is written with its %, as `40%`" : "";
  return `- ${b.file} {${b.anchor}} series "${oneLine(name)}"${where}: written as ${list(typed)}, drawn as ${list(drawn.values)} ${formatWords(b.file, b.now)}${hundredfold}`;
}

interface SentSeries {
  readonly name: string;
  readonly values: readonly (number | null)[];
  readonly kept?: readonly (number | null)[];
}

/** `mine`: the agent's files as the save read them, which hold the values as written. */
export function chartReadback(
  written: readonly Change[],
  layout: Layout,
  mine: ReadonlyMap<string, string>,
  base: DeckBase,
): string[] {
  const known = knownOf(layout.base);
  const knownMine = knownOf(base, undefined, mine);
  // A long chart's points stand in a file of their own, and its other lines on its slide's.
  const fileOf = (c: Change): string =>
    rowsOf(c.at.file) === null ? c.at.file : (base.slides.find((x) => x.anchor === c.slide)?.file ?? "");
  return written.flatMap((c) => {
    const sent = c.op.series;
    if (c.tool !== "deck.chart" || typeof c.op.chart !== "string" || !Array.isArray(sent)) return [];
    const s = layout.base.slides.find((x) => x.anchor === c.slide);
    const now = chartIn(parseSlide(layout.files.get(s?.file ?? "")?.text ?? "", known), c.op.chart);
    if (s === undefined || now === null) return [];
    const typed = chartIn(parseSlide(mine.get(fileOf(c)) ?? "", knownMine), c.op.chart);
    const beside = { file: s.file, anchor: c.op.chart, now, typed, asked: "numberFormat" in c.op };
    const code = now.numberFormat === null ? null : formatsOf(now.numberFormat.text).own;
    const own = (sent as SentSeries[]).map((x) => {
      const wrote = typed?.series.find((y) => plainOf(y.name) === x.name)?.values ?? [];
      const values = wrote.length === x.values.length ? wrote : x.values.map((v) => (v === null ? EMPTY_POINT : String(v)));
      return drawnOtherwise(beside, x.name, values, x.kept);
    });
    // A number format set over series the save wrote no value of: named where it draws their bare figures a hundredfold.
    const others = (beside.asked ? (typed?.series ?? []) : []).filter(
      (x) => !(sent as SentSeries[]).some((y) => y.name === plainOf(x.name)) && x.values.some((v) => stretched(v, code)),
    );
    return [...own, ...others.map((x) => drawnOtherwise(beside, plainOf(x.name), x.values))].filter((x) => x !== null);
  });
}

/** Each new chart of the agent's lines beside the one the save made of it: on its slide, of its series' names, once. */
function madeCharts(base: DeckBase, layout: Layout, mine: ReadonlyMap<string, string>, made: ReadonlyMap<string, string>): Beside[] {
  const known = knownOf(layout.base);
  const held = new Set(base.pieces);
  const names = (x: ChartNode): string => x.series.map((s) => plainOf(s.name)).join("\n");
  const charts = (text: string): PieceNode[] => allPieces(parseSlide(text, known).pieces).filter((p) => (p.chart?.series.length ?? 0) > 0);
  return [...mine].flatMap(([file, text]) => {
    const anchor = made.get(file) ?? base.slides.find((x) => x.file === file)?.anchor;
    const s = layout.base.slides.find((x) => x.anchor === anchor);
    if (s === undefined || text === base.files[file] || !/\bchart\b/u.test(text)) return [];
    const fresh = charts(layout.files.get(s.file)?.text ?? "").filter((p) => p.anchor !== null && !held.has(p.anchor));
    return charts(text).flatMap(({ anchor: old, chart: typed }): Beside[] => {
      const at = old !== null || typed === null ? -1 : fresh.findIndex((p) => p.chart !== null && names(p.chart) === names(typed));
      const [is] = at < 0 ? [] : fresh.splice(at, 1);
      return is?.anchor == null || is.chart === null ? [] : [{ file: s.file, anchor: is.anchor, now: is.chart, typed, asked: true }];
    });
  });
}

/** The series of the save's new charts that are drawn otherwise than typed, as chartReadback says a standing one's. */
export const newChartReadback = (...at: Parameters<typeof madeCharts>): string[] =>
  madeCharts(...at)
    .flatMap((b) => (b.typed?.series ?? []).map((s) => drawnOtherwise(b, plainOf(s.name), s.values.slice(0, shown(b.now, s)))))
    .filter((x) => x !== null);

/** How many of a series' values the chart's line shows. */
const shown = (now: ChartNode, s: ChartNode["series"][number]): number =>
  now.series.find((x) => plainOf(x.name) === plainOf(s.name))?.values.length ?? 0;
