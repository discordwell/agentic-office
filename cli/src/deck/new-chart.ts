// A new chart written as lines with no anchor: its add (deck.chart add) with its kind, title, data, number format,
// stacking and alt text, then, once the add has made it, its text sizes, its series' colours, its value axis and its
// legend as the chart's look op (new-piece.ts), whether it is a piece of its own line or a new slide's placeholder. What no save
// writes of a new chart is named with why.
import { formatsOf, plainOf, STACK_LINES, type ChartNode, type PieceNode } from "@agentic-office/service/ao/deck";
import type { ChartStack } from "@agentic-office/types";
import { formatKind } from "@agentic-office/service/core/sml";
import type { BlockCtx } from "./blocks.ts";
import { centredSaid } from "./centred.ts";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { chartParas } from "./chart-strays.ts";
import { valueOf } from "./diff-chart.ts";
import { chartLookChanges } from "./diff-chart-look.ts";
import { isMeasured } from "./facts.ts";
import { nameToken, pieceKey, pieceToken, type NewPieceAt } from "./new-piece.ts";
import { clausesOf, strayWords } from "./stray.ts";
import { TEXT_SIZE } from "./text-size.ts";

const KINDS = ["bar", "column", "line", "pie"] as const;

/** What a new chart's line says: its name, the clauses after it and the words after its colon. */
type ChartLine = Pick<PieceNode, "label" | "facts" | "text">;

/** A line's name with no quoted title, which a line copied from a chart that stands holds. */
const untitled = (p: ChartLine): ChartLine => ({ ...p, label: p.label.replace(/"[^"]*"/gu, "") });

/** What a chart's own line may say of its series beside its kind, `chart stacked column` or `· 100% stacked`. */
const STACKS: readonly string[] = ["clustered", ...Object.values(STACK_LINES)];

/** How a new chart's series stack by its own line, as its `stacked` line under it says it; null where it does not say. */
function stackOn(p: ChartLine): ChartStack | null {
  const said = /(100% )?\bstacked\b/u.exec([untitled(p).label, ...p.facts].join(" · "));
  if (said === null) return null;
  return said[1] === undefined ? "stacked" : "percent";
}

/** Why a new chart's line is not taken: a clause that is no kind, stacking or box, or words after its colon. */
function chartStray(p: ChartLine): string | null {
  const words = strayWords(p, "chart");
  if (words !== null) return words;
  const other = clausesOf(untitled(p)).find(
    (x) => !isMeasured(x) && ![...KINDS, ...STACKS].includes(x),
  );
  if (other === undefined) return null;
  const pt = TEXT_SIZE.exec(other)?.[1];
  const goes =
    pt === undefined
      ? "it takes its kind, as `chart column`, and its box, and all else goes on lines under it, its title as `title: Words`"
      : `its texts' sizes go on a line under it, \`text size: ${pt} pt\``;
  return `${q(other)} is no fact a new chart's line takes: ${goes}`;
}

/**
 * A new chart's kind, title, categories, series, number format and stacking from its lines, or why they cannot be
 * written. With no `number format:` line, the engine takes one from the chart's words, and a value's `%` is a
 * hundredth.
 */
export function chartFill(
  p: ChartLine & Pick<PieceNode, "chart">,
): { readonly fill: Record<string, unknown> } | { readonly why: string } {
  const c = p.chart;
  const name = untitled(p).label;
  const kind = KINDS.find((k) => new RegExp(`\\b${k}\\b`, "u").test(name));
  if (kind === undefined)
    return {
      why: "a new chart names its kind: `chart column`, `chart bar`, `chart line` or `chart pie`",
    };
  const stray = chartStray(p);
  if (stray !== null) return { why: stray };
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
  const stack = c.stack?.stack ?? stackOn(p);
  return {
    fill: {
      chart: kind,
      ...(c.title === null || c.title.text === "" ? {} : { title: plainOf(c.title.text) }),
      categories: c.categories.list.map(plainOf),
      series,
      ...(format === null ? {} : { numberFormat: format.own }),
      ...(stack === null ? {} : { stack }),
    },
  };
}

/** The lines under a new chart that no save writes, each named with why. */
export function chartUnsent(file: string, p: PieceNode, problems: Problem[]): void {
  const c = p.chart;
  chartParas(file, p, problems);
  const named = (line: number, why: string): void => {
    problems.push({ at: { file, line }, why });
  };
  for (const a of c?.axes ?? [])
    named(a.line, "a new chart is made with no axis titles, and a save adds none to a chart");
  for (const l of c?.labels ?? [])
    named(l.line, "a new chart's data labels show its values; a save gives a label no words");
}

/**
 * A new chart's text sizes, series' colours, value axis and legend, set once its add has made it in the deck's look,
 * which names none of them; none where no line does. `label`: its line's, which names its kind.
 */
export function chartLook(at: NewPieceAt, label: string, chart: ChartNode, problems: Problem[]): Change[] {
  const series = chart.series.map((s) => ({ ...s, colour: null }));
  const made = { ...chart, series, sizes: null, valueAxis: null, legend: null };
  const ctx = {
    file: at.file,
    slide: at.slide,
    chart: pieceToken(at.key),
    expect: nameToken(at.key),
  };
  return chartLookChanges(ctx, made, chart, problems, { pie: /\bpie\b/u.test(label) }).map((c) => ({ ...c, after: at.key }));
}

/** A new chart's add, at its box or in the slide's empty content placeholder, then its look. */
export function newChart(
  c: BlockCtx,
  at: At,
  p: PieceNode,
  box: Record<string, number> | null,
  problems: Problem[],
): Change[] {
  const f = chartFill(p);
  if ("why" in f) {
    problems.push({ at, why: f.why });
    return [];
  }
  chartUnsent(c.file, p, problems);
  const { chart, ...rest } = f.fill;
  // With no box the engine takes the slide's empty content placeholder, else where its layout has one.
  const place = box ?? {};
  const alt = p.alt === null || p.alt.text === "" ? {} : { alt: plainOf(p.alt.text) };
  const key = pieceKey(c.file, p.line);
  const add = change(
    at,
    `a ${String(chart)} chart added${centredSaid(p.box)}`,
    "deck.chart",
    { add: chart, slide: c.slide, ...place, ...rest, ...alt },
    [c.slide],
    c.slide,
    c.after,
  );
  const piece = { ...c, line: p.line, key };
  const look = p.chart === null ? [] : chartLook(piece, p.label, p.chart, problems);
  return [{ ...add, makes: key }, ...look];
}
