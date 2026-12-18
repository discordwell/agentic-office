// A new chart written as lines with no anchor: its add (deck.chart add) with its kind, title, data, number format,
// stacking and alt text, then, once the add has made it, its series' colours and value axis as the chart's look op
// (new-piece.ts). What no save writes of a new chart is named with why.
import { formatsOf, plainOf, type ChartNode, type PieceNode } from "@agentic-office/service/ao/deck";
import { formatKind } from "@agentic-office/service/core/sml";
import type { BlockCtx } from "./blocks.ts";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { valueOf } from "./diff-chart.ts";
import { chartLookChanges } from "./diff-chart-look.ts";
import { nameToken, pieceKey, pieceToken, type NewPieceAt } from "./new-piece.ts";

const KINDS = ["bar", "column", "line", "pie"] as const;

/**
 * A new chart's kind, title, categories, series, number format and stacking from its lines, or why they cannot be
 * written. With no `number format:` line, the engine takes one from the chart's words, and a value's `%` is a
 * hundredth.
 */
export function chartFill(
  label: string,
  c: ChartNode | null,
): { readonly fill: Record<string, unknown> } | { readonly why: string } {
  const kind = KINDS.find((k) => new RegExp(`\\b${k}\\b`, "u").test(label));
  if (kind === undefined)
    return {
      why: "a new chart names its kind: `chart column`, `chart bar`, `chart line` or `chart pie`",
    };
  if (c?.categories == null || c.series.length === 0)
    return { why: 'a new chart needs a `categories:` line and at least one `series "Name":` line' };
  const format = c.numberFormat === null ? null : formatsOf(c.numberFormat.text);
  if (format !== null && (format.own === "" || format.parts.length > 0))
    return {
      why: "a new chart takes one number format: write one code, as `number format: #,##0`",
    };
  const pct = format === null || formatKind(format.own) === "percent";
  const series: { name: string; values: (number | null)[] }[] = [];
  for (const s of c.series) {
    const values = s.values.map((v) => valueOf(v, pct));
    const bad = values.findIndex((v) => v === undefined);
    if (bad >= 0) return { why: `${q(s.values[bad] ?? "")} in series "${s.name}" is not a number` };
    series.push({ name: plainOf(s.name), values: values.map((v) => v ?? null) });
  }
  return {
    fill: {
      chart: kind,
      ...(c.title === null || c.title.text === "" ? {} : { title: plainOf(c.title.text) }),
      categories: c.categories.list.map(plainOf),
      series,
      ...(format === null ? {} : { numberFormat: format.own }),
      ...(c.stack === null ? {} : { stack: c.stack.stack }),
    },
  };
}

/** Why a new piece's `alt:` line waits, where the save that makes it takes none. */
export const LATER_ALT =
  "the save that makes this piece takes no alt text for it: once it is made, write the words on its own alt: line and save again";

/**
 * The lines under a new chart that no save writes, each named with why; its title, data and alt text are written.
 * `look`: whether the save writes its series' colours and value axis once it is made, which it does for a chart of
 * its own line, not for one a new slide's add makes in a placeholder.
 */
export function chartUnsent(
  file: string,
  c: ChartNode | null,
  problems: Problem[],
  look = false,
): void {
  const named = (line: number, why: string): void => {
    problems.push({ at: { file, line }, why });
  };
  for (const a of c?.axes ?? [])
    named(a.line, "a new chart is made with no axis titles, and a save adds none to a chart");
  for (const l of c?.labels ?? [])
    named(l.line, "a new chart's data labels show its values; a save gives a label no words");
  if (c?.legend != null)
    named(
      c.legend.line,
      "a save sets no chart's legend: a new chart's legend is its look's, which its line shows after the save",
    );
  const later =
    "a new chart is made in the deck's look: once it is made, change this on its line and save again";
  if (c?.sizes != null) named(c.sizes.line, later);
  // A series line's values are the chart's data, which the save writes: only its colour waits.
  for (const s of look ? [] : (c?.series ?? []))
    if (s.colour !== null)
      named(
        s.line,
        "its values are written, its colour not: a new chart is made in the deck's look: once it is made, write the colour on this line again and save",
      );
  if (c?.valueAxis != null && !look)
    named(
      c.valueAxis.line,
      "a new chart is made with its value axis as the application sets it: once it is made, write this line under it and save again",
    );
}

/**
 * A new chart's series' colours and value axis, set once its add has made it in the deck's look, which names neither;
 * none where no line does.
 */
function chartLook(at: NewPieceAt, chart: ChartNode, problems: Problem[]): Change[] {
  const series = chart.series.map((s) => ({ ...s, colour: null }));
  const made = { ...chart, series, valueAxis: null };
  const ctx = {
    file: at.file,
    slide: at.slide,
    chart: pieceToken(at.key),
    expect: nameToken(at.key),
  };
  return chartLookChanges(ctx, made, chart, problems).map((c) => ({ ...c, after: at.key }));
}

/** A new chart's add, at its box or in the slide's empty content placeholder, then its series' colours and axis. */
export function newChart(
  c: BlockCtx,
  at: At,
  p: PieceNode,
  box: Record<string, number> | null,
  problems: Problem[],
): Change[] {
  const f = chartFill(p.label, p.chart);
  if ("why" in f) {
    problems.push({ at, why: f.why });
    return [];
  }
  chartUnsent(c.file, p.chart, problems, true);
  const { chart, ...rest } = f.fill;
  // With no box the engine takes the slide's empty content placeholder, else where its layout has one.
  const place = box ?? {};
  const alt = p.alt === null || p.alt.text === "" ? {} : { alt: plainOf(p.alt.text) };
  const key = pieceKey(c.file, p.line);
  const add = change(
    at,
    `a ${String(chart)} chart added`,
    "deck.chart",
    { add: chart, slide: c.slide, ...place, ...rest, ...alt },
    [c.slide],
    c.slide,
    c.after,
  );
  const piece = { ...c, line: p.line, key };
  const look = p.chart === null ? [] : chartLook(piece, p.chart, problems);
  return [{ ...add, makes: key }, ...look];
}
