// A chart's lines compared with the base, in two ops the save sends in calls of their own: its words and data, then its
// look. A chart's series go by their names, so of two series lines of one name in a chart that holds one, the later is
// a new series that lacks a name of its own: it is named, not written, and the first line's values stay the series'.
import type { ChartNode, PieceNode } from "@agentic-office/service/ao/deck";
import type { At, Change, Problem } from "./change.ts";
import { headTitle } from "./chart-head.ts";
import { chartKindOf, chartLookChanges } from "./diff-chart-look.ts";
import { chartChanges } from "./diff-chart.ts";

const count = (c: ChartNode, name: string): number => c.series.filter((s) => s.name === name).length;

/** `now` without the later lines of a name, each named among `problems`. */
function seriesOnce(file: string, base: ChartNode, now: ChartNode, problems: Problem[]): ChartNode {
  if (now.series.length <= base.series.length) return now;
  const extra = now.series.filter(
    (s, i) =>
      now.series.slice(0, i).filter((x) => x.name === s.name).length >= Math.max(1, count(base, s.name)),
  );
  for (const s of extra)
    problems.push({
      at: { file, line: s.line },
      why: `a second series named "${s.name}": a chart's series go by their names, so give a new one a name of its own, or delete this line`,
    });
  return extra.length === 0 ? now : { ...now, series: now.series.filter((s) => !extra.includes(s)) };
}

/** A long chart's points changed on its lines and in its file of points, which may say two things of one: neither is written. */
function inTwo(c: { file: string; chart: string }, now: ChartNode, at: At, problems: Problem[]): Change[] {
  const lines = [now.categories, ...now.series].flatMap((x) => (x === null ? [] : [x.line]));
  problems.push(
    { at, why: `the points of {${c.chart}} are changed here and on its lines in ${c.file}: put every change here, and those lines back as they were` },
    { at: { file: c.file, line: lines[0] ?? null, lines }, why: `the points of {${c.chart}} are changed here and in ${at.file}, which holds every one: change them there` },
  );
  return [];
}

interface PieceAt {
  readonly file: string;
  readonly slide: string;
  /** Each piece's name in the file, by anchor. */
  readonly names: ReadonlyMap<string, string>;
}

/** The changes of the chart piece `a`. */
export function charts(c: PieceAt, a: string, base: PieceNode, now: PieceNode, problems: Problem[]): Change[] {
  if (base.chart === null || now.chart === null) return [];
  const ctx = { file: c.file, slide: c.slide, chart: a, expect: c.names.get(a) ?? "" };
  const written = seriesOnce(c.file, base.chart, now.chart, problems);
  const chart = headTitle(c.file, base, now, written, problems);
  return [
    ...(chart.twice === undefined
      ? chartChanges({ ...ctx, alt: base.alt?.text ?? "" }, base.chart, chart, problems)
      : inTwo(ctx, chart, chart.twice, problems)),
    ...chartLookChanges(ctx, base.chart, { ...written, title: chart.title }, problems, { kind: chartKindOf(base) }),
  ];
}
