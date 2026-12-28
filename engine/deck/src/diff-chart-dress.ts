// A chart's lines of what it is given beside its data, against the base: its title and its axes' titles where it has none
// yet or loses one (other words for one it has go as a word edit), its `gridlines:` line, its `second value axis:` line's
// ends, and the values at its points, by its `data labels` line and its series' own words. A line taken out is as its
// chart is with no such line: no title, gridlines from its values, ends of the application's own, no labels. Each goes as
// a look of its own, so that one refused holds back no other.
import {
  endsOf,
  GRIDLINES,
  isGridlines,
  labelsAsked,
  plainOf,
  settingWhy,
  type ChartNode,
  type SeriesAsks,
} from "@agentic-office/service/ao/deck";
import type { ChartKind } from "@agentic-office/types";
import { q, type Problem } from "./change.ts";
import { atPlace, seriesPairs } from "./chart-series.ts";

/** One look a line asks for: where, what the receipt says of it, and the op's own fields. */
export interface DressAsk {
  readonly line: number | null;
  readonly what: string;
  readonly op: Record<string, unknown>;
}

interface Asked {
  readonly file: string;
  readonly base: ChartNode;
  readonly now: ChartNode;
  readonly kind: ChartKind | null;
  /** A chart this save makes: what its lines leave out is as it was made. */
  readonly fresh: boolean;
}

/** A title's words; null for a title taken out, left empty or `none`. */
export const titleWordsOf = (x: { readonly text: string } | null | undefined): string | null =>
  x == null || x.text.trim() === "" || /^none$/iu.test(x.text.trim()) ? null : x.text;

function titleAsk({ base, now, fresh }: Asked): DressAsk[] {
  const [was, is] = [titleWordsOf(base.title), titleWordsOf(now.title)];
  // `title: none` over a line with no words takes off the name an application writes over a lone series.
  const named = is === null && was === null && now.title?.text.trim() !== "" && now.title !== null && base.title?.text !== now.title.text;
  if (fresh || (was !== null && is !== null) || (was === is && !named)) return [];
  const line = now.title?.line ?? base.title?.line ?? null;
  return [
    is === null
      ? { line, what: was === null ? "no title" : `title ${q(was)} taken off`, op: { dress: { title: null } } }
      : { line, what: `title set: ${q(is)}`, op: { dress: { title: plainOf(is) } } },
  ];
}

/** The axis a line's title is of, as the op names it. */
const AXIS: Readonly<Record<string, "category" | "value" | "second">> = {
  category: "category",
  date: "category",
  value: "value",
  "second value": "second",
};

function axisTitleAsks({ base, now }: Asked, why: (key: "category axis title" | "value axis title" | "second value axis title", line: number) => boolean): DressAsk[] {
  const names = [...new Set([...base.axes, ...now.axes].map((a) => a.axis))];
  return names.flatMap((name): DressAsk[] => {
    const axis = AXIS[name];
    const [b, n] = [base.axes.find((a) => a.axis === name), now.axes.findLast((a) => a.axis === name)];
    const [was, is] = [titleWordsOf(b), titleWordsOf(n)];
    const line = n?.line ?? b?.line ?? null;
    if (axis === undefined || (was === null) === (is === null)) return [];
    const said = axis === "second" ? "second value axis title" : (`${axis} axis title` as const);
    if (is !== null && why(said, line ?? 0)) return [];
    return [{ line, what: is === null ? `${said} ${q(was ?? "")} taken off` : `${said} set: ${q(is)}`, op: { dress: { axisTitles: { [axis]: is === null ? null : plainOf(is) } } } }];
  });
}

const RUN: Readonly<Record<(typeof GRIDLINES)[number], string>> = {
  values: "gridlines from its values",
  categories: "gridlines from its categories",
  both: "gridlines both ways",
  none: "no gridlines",
};

function gridAsk({ file, base, now, fresh }: Asked, problems: Problem[]): DressAsk[] {
  if (fresh && now.gridlines === null) return [];
  const [was, is] = [base.gridlines?.text ?? GRIDLINES[0], now.gridlines?.text ?? GRIDLINES[0]];
  if (!isGridlines(is)) {
    problems.push({ at: { file, line: now.gridlines?.line ?? null }, why: `${q(is)} is no gridlines of a chart: write \`gridlines: none\`, values, categories or both` });
    return [];
  }
  if (was === is && !fresh) return [];
  return [{ line: (now.gridlines ?? base.gridlines)?.line ?? null, what: RUN[is], op: { dress: { gridlines: is } } }];
}

function secondEnds({ file, base, now }: Asked, problems: Problem[]): DressAsk[] {
  const [was, is] = [base.secondAxis, now.secondAxis].map((x) => endsOf(x?.text ?? "auto to auto"));
  const line = (now.secondAxis ?? base.secondAxis)?.line ?? null;
  if (is === undefined || typeof is === "string") {
    problems.push({ at: { file, line }, why: is ?? "" });
    return [];
  }
  if (typeof was === "object" && was.min === is.min && was.max === is.max) return [];
  // An axis that goes with its series takes its ends along.
  if (now.secondAxis === null && !now.series.some((s) => s.asks.second === true)) return [];
  return [{ line, what: `second value axis set: ${is.min ?? "auto"} to ${is.max ?? "auto"}`, op: { dress: { secondEnds: is } } }];
}

/** The end a bar chart's first bar is asked at; a line taken out leaves it where it is. */
function firstAsk({ base, now }: Asked): DressAsk[] {
  const is = now.firstAt;
  if (is === null || is.text === base.firstAt?.text) return [];
  return [{ line: is.line, what: `first bar set at the ${is.text}`, op: { dress: { firstAt: is.text } } }];
}

function labelsAsk({ file, base, now, fresh }: Asked, problems: Problem[]): DressAsk[] {
  const said = now.labelled?.text ?? "none";
  if (said !== "on" && said !== "none") {
    problems.push({ at: { file, line: now.labelled?.line ?? null }, why: `${q(`data labels: ${said}`)}: write \`data labels\`, which writes each point's value at it, or \`data labels: none\`; their code is the \`number format:\` line's` });
    return [];
  }
  const asks = now.series.some((s) => s.asks.labels !== undefined);
  if (fresh && now.labelled === null && !asks) return [];
  const had = labelsAsked(base.labelled?.text === "on", base.series);
  const pairs = seriesPairs(base, now);
  // Where series come, go or take other names, a line typed with no word of labels keeps those of the series it is.
  const same = base.series.map((s) => s.name).join("\n") === now.series.map((s) => s.name).join("\n");
  const kept = (i: number): SeriesAsks => (same || pairs[i]?.asks.labels === undefined ? {} : { labels: pairs[i].asks.labels });
  const want = labelsAsked(said === "on", now.series.map((s, i) => ({ asks: { ...kept(i), ...s.asks } })));
  const some = had.includes(true);
  const other = now.series.filter((_, i) => {
    const b = pairs[i];
    return fresh || (b === undefined ? some || want[i] === true : had[base.series.indexOf(b)] !== want[i]);
  });
  // A new series in a chart whose every point is labelled is labelled as the others are.
  if (other.length === 0 || (!fresh && want.every((x) => x) && had.every((x) => x))) return [];
  const shown = (s: (typeof other)[number]): boolean => want[now.series.indexOf(s)] === true;
  const named = (on: boolean): string => other.filter((s) => shown(s) === on).map((s) => q(s.name)).join(", ");
  const whole = want.every((x) => x) ? "data labels at each point" : want.every((x) => !x) ? "no data labels" : null;
  const parts = [named(true) === "" ? "" : `data labels on ${named(true)}`, named(false) === "" ? "" : `none on ${named(false)}`];
  return [
    {
      line: (now.labelled ?? other.find((s) => s.asks.labels !== undefined) ?? base.labelled ?? other[0])?.line ?? null,
      what: whole ?? parts.filter((x) => x !== "").join(", "),
      op: { seriesLabels: other.map((s) => ({ series: plainOf(s.name), ...atPlace(base, now, s), shown: shown(s) })) },
    },
  ];
}

/** The looks a chart's lines ask for beside its colours, places, stack, legend and sizes; each problem named. */
export function dressAsks(a: Asked, problems: Problem[]): DressAsk[] {
  const second = a.now.series.some((s) => s.asks.second === true);
  const none = (key: Parameters<typeof settingWhy>[2], line: number | null): boolean => {
    const why = settingWhy(a.kind, second, key);
    if (why !== null) problems.push({ at: { file: a.file, line }, why });
    return why !== null;
  };
  const grid = a.now.gridlines !== null && none("gridlines", a.now.gridlines.line);
  const ends = a.now.secondAxis !== null && none("second value axis", a.now.secondAxis.line);
  const first = a.now.firstAt !== null && none("first at", a.now.firstAt.line);
  return [
    ...titleAsk(a),
    ...axisTitleAsks(a, none),
    ...(grid || (a.kind === "pie" && a.now.gridlines === null) ? [] : gridAsk(a, problems)),
    ...(ends ? [] : secondEnds(a, problems)),
    ...(first ? [] : firstAsk(a)),
    ...labelsAsk(a, problems),
  ];
}

/** Whether a new chart's lines ask for what only its value axis or bars with no labels show, however few its points. */
export const asksAxes = (c: ChartNode): boolean =>
  c.labelled?.text === "none" ||
  c.series.some((s) => s.asks.labels !== undefined) ||
  (c.gridlines !== null && c.gridlines.text !== "none") ||
  c.axes.some((a) => a.axis === "value" && titleWordsOf(a) !== null);
