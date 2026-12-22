// A new chart written as lines with no anchor: its add (deck.chart add) with its kind, title, data, number format,
// stacking and alt text, then, once the add has made it, its text sizes, its series' colours, its value axis and its
// legend as the chart's look op (new-piece.ts), whether it is a piece of its own line or a new slide's placeholder. What no save
// writes of a new chart is named with why.
import { formatsOf, placesAsked, plainOf, STACK_LINES, type ChartNode, type PieceNode } from "@agentic-office/service/ao/deck";
import type { ChartStack } from "@agentic-office/types";
import type { BlockCtx } from "./blocks.ts";
import { centredSaid } from "./centred.ts";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { isPercent, numbersOf } from "./chart-points.ts";
import { chartParas } from "./chart-strays.ts";
import { asksAxes, titleWordsOf } from "./diff-chart-dress.ts";
import { chartKindOf, chartLookChanges } from "./diff-chart-look.ts";
import { CHART_INK, isMeasured, kindOf } from "./facts.ts";
import { nameToken, pieceKey, pieceToken, type NewPieceAt } from "./new-piece.ts";
import { clausesOf, strayWords } from "./stray.ts";
import { TEXT_SIZE } from "./text-size.ts";
import { typedFormat } from "./typed-format.ts";

const KINDS = ["bar", "column", "line", "pie"] as const;

/** A kind that names no one of them: `chart combo`. */
const COMBINED = /\b(?:combo|combination|combined|mixed)\b/iu;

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
  if (kindOf(other) === "words") return `${q(other)} is no fact of a new chart's own line: ${CHART_INK}`;
  const pt = TEXT_SIZE.exec(other)?.[1];
  const goes =
    pt === undefined
      ? "it takes its kind, as `chart column`, and its box, and all else goes on lines under it, its title as `title: Words`"
      : `its texts' sizes go on a line under it, \`text size: ${pt} pt\``;
  return `${q(other)} is no fact a new chart's line takes: ${goes}`;
}

/**
 * A new chart's kind, title, categories, series, number format and stacking from its lines, or why they cannot be
 * written. With no `number format:` line, the values' own signs and decimals give one (typed-format.ts), else the
 * engine takes one from the chart's words.
 */
export function chartFill(
  p: ChartLine & Pick<PieceNode, "chart">,
): { readonly fill: Record<string, unknown> } | { readonly why: string } {
  const c = p.chart;
  const name = untitled(p).label;
  const [kind, second] = KINDS.filter((k) => new RegExp(`\\b${k}\\b`, "u").test(name));
  if (second !== undefined || COMBINED.test(name))
    return {
      why: "a new chart names one kind, and a series drawn otherwise says so on its own line: `chart column`, with `series \"Name\": 10 · 20 · as line` under it, or `· as line · on second axis`",
    };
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
  const code = format?.own ?? typedFormat(c.series);
  const read = { percent: code === null || isPercent(code), code: format?.own ?? null, kept: [] };
  const series: { name: string; values: (number | null)[]; format?: string }[] = [];
  for (const s of c.series) {
    const n = numbersOf(s, read);
    if ("why" in n) return { why: `series "${s.name}": ${n.why}` };
    // Rates beside sums, or money beside counts: each series in the form it was typed in.
    const own = code === null ? typedFormat([s]) : null;
    series.push({ name: plainOf(s.name), values: n.values, ...(own === null ? {} : { format: own }) });
  }
  const stack = c.stack?.stack ?? stackOn(p);
  const title = titleWordsOf(c.title);
  const places = placesAsked(kind, c.series);
  if (typeof places === "string") return { why: places };
  const apart = (places ?? []).flatMap((x, i) =>
    x.as === kind && !x.second ? [] : [{ series: series[i]?.name ?? "", as: x.as, second: x.second }],
  );
  return {
    fill: {
      chart: kind,
      ...(title === null ? {} : { title: plainOf(title) }),
      categories: c.categories.list.map(plainOf),
      series,
      ...(code === null ? {} : { numberFormat: code }),
      ...(stack === null ? {} : { stack }),
      ...(apart.length === 0 ? {} : { seriesPlaces: apart }),
      ...(asksAxes(c) ? { axes: true } : {}),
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
  for (const l of c?.labels ?? [])
    named(l.line, "a new chart's data labels show its values; a save gives a label no words");
}

/**
 * A new chart's text sizes, series' colours, value axis and legend, set once its add has made it in the deck's look,
 * which names none of them; none where no line does. `label`: its line's, which names its kind.
 */
export function chartLook(at: NewPieceAt, label: string, chart: ChartNode, problems: Problem[]): Change[] {
  const series = chart.series.map((s) => ({ ...s, colour: null }));
  const made = {
    ...chart,
    series,
    axes: [],
    sizes: null,
    valueAxis: null,
    secondAxis: null,
    gridlines: null,
    labelled: null,
    firstAt: null,
    tickLabels: null,
    ink: null,
    legend: null,
  };
  const ctx = {
    file: at.file,
    slide: at.slide,
    chart: pieceToken(at.key),
    expect: nameToken(at.key),
  };
  return chartLookChanges(ctx, made, chart, problems, { kind: chartKindOf({ label, facts: [] }), fresh: true }).map((c) => ({ ...c, after: at.key }));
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
