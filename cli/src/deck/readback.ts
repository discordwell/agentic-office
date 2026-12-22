// A chart's values read back after a save: a series the save wrote is drawn by the chart's own number format, so a
// value written as `84%` may be drawn otherwise when the chart keeps whole numbers, and one written bare may be drawn
// with a sign. Each written series whose drawn values do not read as the values written, both read in the chart's
// code, or carry other signs than the agent wrote (a format the save sets may add one), is named with the chart's
// number format and the line that sets it.
import {
  allPieces,
  EMPTY_POINT,
  formatsOf,
  oneLine,
  plainOf,
  parseSlide,
  type ChartNode,
  rowsOf,
  type SlideDoc,
} from "@agentic-office/service/ao/deck";
import { CHART_POINTS } from "@agentic-office/contracts";
import type { Change } from "./change.ts";
import { hundredths, valueIn } from "./chart-points.ts";
import { knownOf, type DeckBase, type Layout } from "./folder.ts";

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

/** `mine`: the agent's files as the save read them, which hold the values as written. */
export function chartReadback(
  written: readonly Change[],
  layout: Layout,
  mine: ReadonlyMap<string, string>,
  base: DeckBase,
): string[] {
  const out: string[] = [];
  const known = knownOf(layout.base);
  const knownMine = knownOf(base, undefined, mine);
  // A long chart's points stand in a file of their own, and its other lines on its slide's.
  const fileOf = (c: Change): string =>
    rowsOf(c.at.file) === null ? c.at.file : (base.slides.find((x) => x.anchor === c.slide)?.file ?? "");
  for (const c of written) {
    const series = c.op.series;
    if (c.tool !== "deck.chart" || typeof c.op.chart !== "string" || !Array.isArray(series))
      continue;
    const s = layout.base.slides.find((x) => x.anchor === c.slide);
    const text = s === undefined ? undefined : layout.files.get(s.file)?.text;
    if (s === undefined || text === undefined) continue;
    const chart = chartIn(parseSlide(text, known), c.op.chart);
    const mineOf = chartIn(parseSlide(mine.get(fileOf(c)) ?? "", knownMine), c.op.chart);
    // A format the same save set is the agent's own: a sign it adds is not named, a sign written and not drawn is.
    const asked = "numberFormat" in c.op;
    for (const sent of series as { name: string; values: (number | null)[]; kept?: (number | null)[] }[]) {
      const drawn = chart?.series.find((x) => plainOf(x.name) === sent.name);
      if (chart === null || drawn === undefined) continue;
      const pct = hundredths(chart, drawn);
      const code = chart.numberFormat === null ? null : formatsOf(chart.numberFormat.text).own;
      const wrote = mineOf?.series.find((x) => plainOf(x.name) === sent.name)?.values ?? [];
      const typed =
        wrote.length === sent.values.length ? wrote : sent.values.map((v) => (v === null ? EMPTY_POINT : String(v)));
      // Each value as written, read in the code the chart now draws in, as a reader of both lines reads them; a point
      // that keeps its number was not written.
      const holds = (v: string, i: number): boolean => {
        const now = drawn.values[i] ?? "";
        if (v === now || (sent.kept?.[i] ?? null) !== null) return true;
        const signed = asked ? [...signs(v)].every((x) => signs(now).includes(x)) : signs(v) === signs(now);
        return signed && near(valueIn(code, now, pct), valueIn(code, v, pct));
      };
      const off = typed.flatMap((v, i) => (holds(v, i) ? [] : [i]));
      if (off.length === 0) continue;
      // Of a long series, its first few points that differ.
      const said = typed.length > CHART_POINTS ? off.slice(0, 3) : [...typed.keys()];
      const list = (xs: readonly string[]): string => said.map((i) => xs[i] ?? "").join(" · ");
      const where = typed.length > CHART_POINTS ? ` at ${said.map((i) => chart.categories?.list[i] ?? "").join(", ")}` : "";
      out.push(
        `- ${s.file} {${c.op.chart}} series "${oneLine(sent.name)}"${where}: written as ${list(typed)}, drawn as ${list(drawn.values)} ${formatWords(s.file, chart)}`,
      );
    }
  }
  return out;
}
