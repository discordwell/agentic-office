// A chart's look on its lines: its `text size:` line, each of its texts' size in points by part (title, an axis, an
// axis title, data labels, legend), a size with no part every text's not named beside it, and a series line's `· colour X`, a theme colour such as accent1 or six hex
// digits, its `value axis:` line, its start and end, each a number or auto, and its `stacked` or `100% stacked` line,
// none for side by side. A changed size, colour, end or stack goes as deck.chart's look op, which PowerPoint's own font
// size, series fill, axis bounds and chart type write. A new slide size leaves a chart's text at its size: only this
// line sets it.
import {
  axisRangeOf,
  nbsp,
  STACK_LINES,
  type ChartNode,
  type SeriesNode,
} from "@agentic-office/service/ao/deck";
import { CHART_SIZE_PARTS } from "@agentic-office/contracts/deck";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { colourOf } from "./diff-colours.ts";

interface ChartCtx {
  readonly file: string;
  readonly slide: string;
  readonly chart: string;
  readonly expect: string;
}

const PART = /^(?:(.+?) )?(\d+(?:\.\d+)?)(?: ?pt)?$/u;
/** The part of a size that names none: every text of the chart the line does not name. */
const ALL = "all";
/** The texts a new chart may draw, as its line names them. */
const NEW_TEXTS = "title, category axis, value axis, data labels or legend";

/** A `text size:` line's sizes by part, or the first part that is no size. */
export function sizesOf(text: string): Map<string, number> | { readonly bad: string } {
  const out = new Map<string, number>();
  for (const part of text.split("·").map((x) => x.trim())) {
    if (part === "") continue;
    const m = PART.exec(part);
    if (m === null) return { bad: part };
    out.set((m[1] ?? ALL).trim(), Number(m[2]));
  }
  return out;
}

/**
 * Each part whose size the line changed, or why one is not written. With no `text size:` line in the base, as under a
 * new chart, each part the line names goes as it is: the engine says which texts the chart draws.
 */
function sizeAsks(
  c: ChartCtx,
  base: ChartNode,
  now: ChartNode,
  problems: Problem[],
): { part: string; pt: number }[] {
  if (now.sizes === null || now.sizes.text === (base.sizes?.text ?? "")) return [];
  const at = { file: c.file, line: now.sizes.line };
  const [was, is] = [sizesOf(base.sizes?.text ?? ""), sizesOf(now.sizes.text)];
  if ("bad" in is) {
    problems.push({
      at,
      why: `${q(is.bad)} is no text size: write each part with its size in points, as \`legend 18 pt\`, or one size for every text, as \`16 pt\``,
    });
    return [];
  }
  const had = base.sizes === null || "bad" in was ? null : was;
  const parts: readonly string[] = had === null ? CHART_SIZE_PARTS : [...had.keys(), ALL];
  const unknown = [...is.keys()].filter((p) => !parts.includes(p));
  if (unknown.length > 0) {
    const none = unknown.join(" and no ");
    problems.push({
      at,
      why:
        had === null
          ? `a chart has no text named ${none}: name its ${NEW_TEXTS}, or give one size for every text, as \`16 pt\``
          : `{${c.chart}} draws no ${none}: its texts are ${parts.filter((p) => p !== ALL).join(", ")}`,
    });
    return [];
  }
  const asks = [...is].map(([part, pt]) => ({ part, pt }));
  if (had === null) return asks;
  const all = is.get(ALL);
  return [...had].flatMap(([part, pt]) => {
    const asked = is.get(part) ?? all ?? pt;
    return asked === pt ? [] : [{ part, pt: asked }];
  });
}

/** The base's series a line stands for: by place when the count is the same, else by name. */
function pairOf(base: ChartNode, now: ChartNode, s: SeriesNode, i: number): SeriesNode | undefined {
  return base.series.length === now.series.length
    ? base.series[i]
    : base.series.find((b) => b.name === s.name);
}

/** Each series whose line names a new colour, or why one is not written. */
function colourAsks(
  c: ChartCtx,
  base: ChartNode,
  now: ChartNode,
  problems: Problem[],
): { series: string; colour: string; line: number }[] {
  return now.series.flatMap((s, i) => {
    if (s.colour === null || s.colour === (pairOf(base, now, s, i)?.colour ?? null)) return [];
    const colour = colourOf(s.colour);
    if (colour === null) {
      problems.push({
        at: { file: c.file, line: s.line },
        why: `${q(s.colour)} is no colour: write six hex digits, or a theme colour such as accent1`,
      });
      return [];
    }
    return [{ series: nbsp(s.name), colour, line: s.line }];
  });
}

/** The value axis's ends its line asks for, both auto where the line was deleted; or why the line is not written. */
function axisAsk(
  c: ChartCtx,
  base: ChartNode,
  now: ChartNode,
  problems: Problem[],
): { readonly min: number | null; readonly max: number | null } | null {
  const was = axisRangeOf(base.valueAxis?.text ?? "auto to auto");
  const is = axisRangeOf(now.valueAxis?.text ?? "auto to auto");
  if (typeof is === "string") {
    problems.push({ at: { file: c.file, line: now.valueAxis?.line ?? null }, why: is });
    return null;
  }
  return typeof was !== "string" && was.min === is.min && was.max === is.max ? null : is;
}

/**
 * The chart's look op for lines that changed its sizes, its series' colours, its value axis or its stacking; none
 * where none did.
 */
export function chartLookChanges(
  c: ChartCtx,
  base: ChartNode,
  now: ChartNode,
  problems: Problem[],
): Change[] {
  const sizes = sizeAsks(c, base, now, problems);
  const colours = colourAsks(c, base, now, problems);
  const axis = axisAsk(c, base, now, problems);
  const [was, is] = [base.stack?.stack ?? null, now.stack?.stack ?? null];
  const stack = was === is ? undefined : is;
  if (sizes.length === 0 && colours.length === 0 && axis === null && stack === undefined) return [];
  const line =
    sizes.length > 0
      ? now.sizes?.line
      : (colours[0]?.line ?? now.valueAxis?.line ?? now.stack?.line ?? base.stack?.line);
  const at: At = { file: c.file, line: line ?? now.sizes?.line ?? null };
  const what = [
    ...(sizes.length === 0
      ? []
      : [`text size set: ${sizes.map((s) => `${s.part === ALL ? "" : `${s.part} `}${s.pt} pt`).join(", ")}`]),
    ...colours.map((x) => `series "${x.series}" coloured ${x.colour}`),
    ...(axis === null ? [] : [`value axis set: ${axis.min ?? "auto"} to ${axis.max ?? "auto"}`]),
    ...(stack === undefined
      ? []
      : [stack === null ? "series set side by side" : `series ${STACK_LINES[stack]}`]),
  ].join("; ");
  const op = {
    chart: c.chart,
    expect: c.expect,
    sizes,
    seriesColours: colours.map(({ series, colour }) => ({ series, colour })),
    ...(axis === null ? {} : { valueAxis: axis }),
    ...(stack === undefined ? {} : { stack }),
  };
  return [change(at, `{${c.chart}} ${what}`, "deck.chart", op, [c.chart], c.slide)];
}
