// A chart's look on its lines: its `text size:` line, each of its texts' size in points by part (title, an axis, an
// axis title, data labels, legend), a size with no part every text's not named beside it, and a series line's `· colour X`, a theme colour such as accent1 or six hex
// digits, its `value axis:` line, its start and end, each a number or auto, and its `stacked` or `100% stacked` line,
// none for side by side, its `labels:` line, where its
// categories' names stand, next to the axis with no such line, its `text colour:` line, the colour of its words, and its `legend:` line, the side it stands at, none with no such line. A changed size, colour,
// end, stack or side goes as deck.chart's look op, which PowerPoint's own font size, series fill, axis bounds, chart type
// and legend options write, its titles, gridlines and labels beside them (diff-chart-dress.ts). A new slide size leaves a chart's text at its size: only this
// line sets it.
import {
  type ChartNode,
  colourOf,
  endsOf,
  LEGEND_WORDS,
  legendWords,
  type PieceNode,
  placesAsked,
  plainOf,
  type SeriesNode,
  STACK_LINES,
} from "@agentic-office/service/ao/deck";
import { CHART_SIZE_PARTS } from "@agentic-office/contracts/deck";
import type { ChartKind, ChartSeriesPlace, NamedPlace } from "@agentic-office/types";
import { atPlace, coloursLeft, seriesPairs } from "./chart-series.ts";
import { change, q, type Change, type Problem } from "./change.ts";
import { dressAsks } from "./diff-chart-dress.ts";
import { noColour } from "./diff-colours.ts";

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
  for (const part of text.split(/[·,]/u).map((x) => x.trim())) {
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
  }
  const asks = [...is].filter(([part]) => !unknown.includes(part)).map(([part, pt]) => ({ part, pt }));
  if (had === null) return asks;
  const all = is.get(ALL);
  return [...had].flatMap(([part, pt]) => {
    const asked = is.get(part) ?? all ?? pt;
    return asked === pt ? [] : [{ part, pt: asked }];
  });
}

/** Each series whose line names a new colour, or why one is not written. */
function colourAsks(
  c: ChartCtx,
  base: ChartNode,
  now: ChartNode,
  problems: Problem[],
): { series: string; at?: number; colour: string; line: number }[] {
  const pairs = seriesPairs(base, now);
  const left = coloursLeft(base, now);
  return now.series.flatMap((s, i) => {
    if (s.colour === null || s.colour === (pairs[i]?.colour ?? null) || left.some((x) => x.line === s.line)) return [];
    const colour = colourOf(s.colour);
    if (colour === null) {
      problems.push({
        at: { file: c.file, line: s.line },
        why: `${q(s.colour)} is no colour: write six hex digits, or a theme colour such as accent1`,
      });
      return [];
    }
    return [{ series: plainOf(s.name), ...atPlace(base, now, s), colour, line: s.line }];
  });
}

/** Each series whose line asks for another place than it has, or why the chart cannot be drawn so. */
function placesAsk(
  c: ChartCtx,
  base: ChartNode,
  now: ChartNode,
  kind: ChartKind | null,
  problems: Problem[],
): (NamedPlace & { readonly line: number })[] {
  const pairs = seriesPairs(base, now);
  const drawn = (s: SeriesNode | undefined): string =>
    `${s?.asks.as ?? kind ?? ""} ${s?.asks.second === true ? 2 : 1}`;
  const other = now.series.filter((s, i) => drawn(s) !== drawn(pairs[i]));
  if (other.length === 0) return [];
  const places = placesAsked(kind ?? "scatter", now.series);
  if (places === null || typeof places === "string") {
    const why = places ?? `{${c.chart}} draws its series in no columns, lines or areas, so none has a place to change`;
    problems.push({ at: { file: c.file, line: other[0]?.line ?? null }, why });
    return [];
  }
  return now.series.flatMap((s, i) => {
    const place = places[i];
    return place === undefined || !other.includes(s) ? [] : [{ series: plainOf(s.name), ...atPlace(base, now, s), ...place, line: s.line }];
  });
}

/** The kind a chart's own line names, `chart column`: columns before areas and lines in one that combines them; null for no kind of ours. */
export function chartKindOf(p: Pick<PieceNode, "label" | "facts">): ChartKind | null {
  const words = [p.label, ...p.facts].join(" ").replace(/"[^"]*"/gu, "");
  return (["bar", "column", "area", "line", "pie", "scatter"] as const).find((k) => new RegExp(`\\b${k}\\b`, "u").test(words)) ?? null;
}

/** The value axis's ends its line asks for, both auto where the line was deleted; or why the line is not written. */
function axisAsk(
  c: ChartCtx,
  base: ChartNode,
  now: ChartNode,
  problems: Problem[],
): { readonly min: number | null; readonly max: number | null } | null {
  const was = endsOf(base.valueAxis?.text ?? "auto to auto");
  const is = endsOf(now.valueAxis?.text ?? "auto to auto");
  if (typeof is === "string") {
    problems.push({ at: { file: c.file, line: now.valueAxis?.line ?? null }, why: is });
    return null;
  }
  return typeof was !== "string" && was.min === is.min && was.max === is.max ? null : is;
}

/**
 * The side its legend's line names, as c:legendPos holds it, null for `none` or a line deleted; undefined where the line asks nothing new, or is
 * no side, which is named. A line where the base has none, as under a new chart, always asks.
 */
function legendAsk(c: ChartCtx, base: ChartNode, now: ChartNode, problems: Problem[]): string | null | undefined {
  if (now.legend === null) return base.legend === null ? undefined : null;
  const is = now.legend.text.toLowerCase();
  if (is === (base.legend?.text ?? null)) return undefined;
  if (is === "none") return null;
  const at = Object.entries(LEGEND_WORDS).find(([, x]) => x === is)?.[0];
  if (at !== undefined) return at;
  problems.push({
    at: { file: c.file, line: now.legend.line },
    why: `${q(now.legend.text)} is no side of a chart: write \`legend: bottom\`, top, left, right or top right, or \`legend: none\`; its text's size goes on the \`text size:\` line, as \`legend 12 pt\``,
  });
  return undefined;
}

/** Where each word of a `labels:` line puts the categories' names, as the look op takes it, and as the receipt says it. */
const NAMES_AT: Readonly<Record<string, readonly [at: string, said: string]>> = {
  low: ["low", "at the low end"],
  high: ["high", "at the high end"],
  "next to axis": ["nextTo", "next to the axis"],
};

/** Where the chart's `labels:` line asks its categories' names to stand; null where it asks nothing new, or is named. */
function namesAsk(c: ChartCtx, base: ChartNode, now: ChartNode, problems: Problem[]): readonly [string, string] | null {
  const [was, is] = [base.tickLabels?.text ?? null, now.tickLabels?.text ?? null];
  if (was === is) return null;
  const to = NAMES_AT[is ?? "next to axis"];
  if (to !== undefined) return to;
  problems.push({
    at: { file: c.file, line: now.tickLabels?.line ?? null },
    why: `\`labels: ${is ?? ""}\` would take the categories' names off the chart: write \`labels: low\`, high or next to axis`,
  });
  return null;
}

const placeSaid = (x: ChartSeriesPlace): string =>
  `as ${x.as === "column" ? "columns" : x.as === "line" ? "a line" : "an area"}${x.second ? " on a second value axis" : ""}`;
/** The colour the chart's `text colour:` line asks for its words, the text's own once deleted; null where it asks nothing new, or is named. */
function inkAsk(c: ChartCtx, base: ChartNode, now: ChartNode, problems: Problem[]): string | null {
  const [was, is] = [base.ink?.text ?? null, now.ink?.text ?? null];
  if (was === is) return null;
  const ink = colourOf(is ?? "tx1");
  if (ink === null) problems.push({ at: { file: c.file, line: now.ink?.line ?? null }, why: noColour(is ?? "") });
  return ink;
}

const legendSaid = (base: ChartNode, at: string | null): string =>
  at !== null ? `legend set at the ${legendWords(at)}` : base.legend === null ? "no legend" : "legend taken out";

/** The texts a new chart of these lines surely draws; a value axis and labels are its look's, so the engine says. */
function surelyDrawn(now: ChartNode, pie: boolean): (part: string) => boolean {
  const legend = now.legend === null ? now.series.length > 1 || pie : now.legend.text !== "none";
  const parts = [
    ALL,
    ...((now.title?.text ?? "") === "" ? [] : ["title"]),
    ...(pie ? [] : ["category axis"]),
    ...(legend ? ["legend"] : []),
  ];
  return (part) => parts.includes(part);
}

/**
 * The chart's look ops for lines that changed its series' colours, its value axis, its stacking, its legend and its
 * texts' sizes, each its own, so that one refused holds back no other; none where no line did. Under a new chart,
 * `fresh`, a size of a text it may not draw goes alone.
 */
export function chartLookChanges(
  c: ChartCtx,
  base: ChartNode,
  now: ChartNode,
  problems: Problem[],
  { kind, fresh = false }: { readonly kind: ChartKind | null; readonly fresh?: boolean },
): Change[] {
  const sizes = sizeAsks(c, base, now, problems);
  const colours = colourAsks(c, base, now, problems);
  const places = placesAsk(c, base, now, kind, problems);
  const axis = axisAsk(c, base, now, problems);
  const [was, is] = [base.stack?.stack ?? null, now.stack?.stack ?? null];
  const legend = legendAsk(c, base, now, problems);
  const out: Change[] = [];
  const send = (line: number | null | undefined, what: string, op: Record<string, unknown>): void => {
    const whole = { chart: c.chart, expect: c.expect, sizes: [], ...op };
    out.push(change({ file: c.file, line: line ?? null }, `{${c.chart}} ${what}`, "deck.chart", whole, [c.chart], c.slide));
  };
  if (places.length > 0)
    send(places[0]?.line, places.map((x) => `series "${x.series}" drawn ${placeSaid(x)}`).join("; "), {
      seriesPlaces: places.map(({ line: _, ...x }) => x),
    });
  if (colours.length > 0)
    send(colours[0]?.line, colours.map((x) => `series "${x.series}" coloured ${x.colour}`).join("; "), {
      seriesColours: colours.map(({ line: _, ...x }) => x),
    });
  if (axis !== null)
    send(now.valueAxis?.line, `value axis set: ${axis.min ?? "auto"} to ${axis.max ?? "auto"}`, { valueAxis: axis });
  if (was !== is)
    send((now.stack ?? base.stack)?.line, is === null ? "series set side by side" : `series ${STACK_LINES[is]}`, { stack: is });
  const names = namesAsk(c, base, now, problems);
  if (names !== null) send((now.tickLabels ?? base.tickLabels)?.line, `categories' names set ${names[1]}`, { tickLabels: names[0] });
  const ink = inkAsk(c, base, now, problems);
  if (ink !== null) send((now.ink ?? base.ink)?.line, `text colour set to ${ink}`, { textColour: ink });
  if (legend !== undefined) send((now.legend ?? base.legend)?.line, legendSaid(base, legend), { legend });
  for (const x of dressAsks({ file: c.file, base, now, kind, fresh }, problems)) send(x.line, x.what, x.op);
  const sure = fresh ? surelyDrawn(now, kind === "pie") : () => true;
  const together = sizes.filter((s) => sure(s.part));
  for (const some of [together, ...sizes.filter((s) => !sure(s.part)).map((s) => [s])])
    if (some.length > 0) {
      const what = some.map((s) => `${s.part === ALL ? "" : `${s.part} `}${s.pt} pt`).join(", ");
      send(now.sizes?.line, `text size set: ${what}`, { sizes: some });
    }
  return out;
}
