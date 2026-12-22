// A long chart's points in a file of their own, charts/<its anchor>.md: a row for each category, a column for each
// series. The chart's own lines show the first of them and name the file. A save reads a chart whole, from its lines
// where the file stands as it was, else from the file (chartWhole).
import { CHART_POINTS, CHART_SERIES } from "@agentic-office/contracts";
import { EMPTY_POINT } from "./chart-number.ts";
import { lineTail } from "./parse-line.ts";
import type { ChartNode, SeriesNode } from "./tree.ts";

/** A chart's points as the folder writes them, all of them. */
export interface ChartTable {
  readonly categories: readonly string[];
  readonly series: readonly { readonly name: string; readonly values: readonly string[] }[];
}

/** A long chart's points as ao wrote them and as the agent's file holds them, with the line of the file's first change. */
export interface ChartRows {
  readonly was: ChartTable;
  readonly now: ChartTable;
  /** Null where the file stands as ao wrote it. */
  readonly line: number | null;
}

export const isLong = (t: ChartTable): boolean =>
  t.categories.length > CHART_POINTS || t.series.length > CHART_SERIES;

export const rowsFile = (anchor: string): string => `charts/${anchor}.md`;
/** The chart a file of points is of; null for any other file. */
export const rowsOf = (path: string): string | null => /^charts\/([a-z0-9]+)\.md$/u.exec(path)?.[1] ?? null;

interface Row {
  readonly cells: readonly string[];
  readonly line: number;
}

const RULE = /^\|(?:\s*:?-+:?\s*\|)+\s*$/u;

/** A row's cells, `\\|` a bar within one. */
const cellsIn = (row: string): string[] =>
  row
    .replace(/^\||(?<!\\)\|$/gu, "")
    .split(/(?<!\\)\|/u)
    .map((c) => lineTail(c.trim().replaceAll("\\|", "|")));

const rowsIn = (text: string): Row[] =>
  text.split("\n").flatMap((l, i) =>
    l.trim().startsWith("|") && !RULE.test(l.trim()) ? [{ cells: cellsIn(l.trim()), line: i + 1 }] : [],
  );

const counted = (n: number): string => `${n} ${n === 1 ? "value" : "values"}`;

/** A file's points; or why it holds none a chart can draw, at its line. */
export function rowsRead(text: string): ChartTable | { readonly why: string; readonly line: number } {
  const [head, ...rows] = rowsIn(text);
  if (head === undefined || rows.length === 0)
    return { why: "it holds no rows of points: write a row of the series' names, then a row for each category", line: 1 };
  const n = head.cells.length - 1;
  if (n < 1) return { why: "its first row names no series: write their names there, after an empty first cell", line: head.line };
  const off = rows.find((r) => r.cells.length !== n + 1);
  if (off !== undefined)
    return {
      why: `this row holds ${counted(off.cells.length - 1)} and the chart has ${n} series: write one for each, ${EMPTY_POINT} for a point with none`,
      line: off.line,
    };
  return {
    categories: rows.map((r) => r.cells[0] ?? ""),
    series: head.cells.slice(1).map((name, k) => ({
      name,
      values: rows.map((r) => r.cells[k + 1] || EMPTY_POINT),
    })),
  };
}

const same = (a: readonly string[], b: readonly string[]): boolean => a.length === b.length && a.every((x, i) => x === b[i]);

/** The first line of `now` that is not `was`'s, or its last where rows were deleted from its end. */
function firstChange(was: string, now: string): number {
  const [a, b] = [was, now].map((t) => t.trimEnd().split("\n")) as [string[], string[]];
  const k = b.findIndex((l, i) => l !== a[i]);
  return k < 0 ? b.length : k + 1;
}

/** The points of a chart's file, from its text as ao wrote it and as it is now; null for a file that reads as none. */
export function chartRows(was: string, now: string): ChartRows | null {
  const [a, b] = [rowsRead(was), rowsRead(now)];
  if ("why" in a) return null;
  if ("why" in b) return { was: a, now: a, line: null };
  const stands = same(a.categories, b.categories) && a.series.length === b.series.length &&
    a.series.every((s, i) => s.name === b.series[i]?.name && same(s.values, b.series[i]?.values ?? []));
  return { was: a, now: b, line: stands ? null : firstChange(was, now) };
}

/** Whether a chart's lines show the first of `t`'s points and no other. */
function showsRows(c: ChartNode, t: ChartTable): boolean {
  const shown = t.series.slice(0, CHART_SERIES);
  return (
    same(c.categories?.list ?? [], t.categories.slice(0, CHART_POINTS)) &&
    c.series.length === shown.length &&
    c.series.every((s, i) => s.name === shown[i]?.name && same(s.values, shown[i]?.values.slice(0, CHART_POINTS) ?? []))
  );
}

/** A chart's lines, each that ends `and N more` with the rest of what it stands for. */
function fromLines(c: ChartNode, t: ChartTable): ChartNode {
  const last = c.series.at(-1)?.line ?? c.categories?.line ?? 0;
  const series = c.series.map((s, i): SeriesNode => {
    const own = t.series.find((x) => x.name === s.name) ?? t.series[i];
    return s.cut ? { ...s, cut: false, values: [...s.values, ...(own?.values.slice(CHART_POINTS) ?? [])] } : s;
  });
  const rest = c.more === true ? t.series.slice(CHART_SERIES) : [];
  return {
    ...c,
    categories:
      c.categories?.cut === true
        ? { ...c.categories, cut: false, list: [...c.categories.list, ...t.categories.slice(CHART_POINTS)] }
        : c.categories,
    series: [...series, ...rest.map((s): SeriesNode => ({ ...s, colour: null, asks: {}, cut: false, line: last }))],
  };
}

/** A chart's file of points, with each series' colour from its line. */
function fromFile(c: ChartNode, rows: NonNullable<ChartNode["rows"]>, now: ChartTable): ChartNode {
  const last = c.series.at(-1)?.line ?? 0;
  const lineOf = (name: string, i: number): SeriesNode | undefined =>
    c.series.find((s) => s.name === name) ?? (now.series.some((s) => s.name === c.series[i]?.name) ? undefined : c.series[i]);
  return {
    ...c,
    rows,
    categories: { list: now.categories, cut: false, line: c.categories?.line ?? last },
    series: now.series.map((s, i): SeriesNode => {
      const own = lineOf(s.name, i);
      return { ...s, colour: own?.colour ?? null, asks: own?.asks ?? {}, cut: false, line: own?.line ?? last };
    }),
  };
}

/** A long chart with every one of its points; `twice` where both its lines and its file were changed. */
export function chartWhole(c: ChartNode, anchor: string, r: ChartRows): ChartNode {
  if (r.line === null) return fromLines(c, r.was);
  const at = { file: rowsFile(anchor), line: r.line };
  return showsRows(c, r.was) ? fromFile(c, at, r.now) : { ...fromLines(c, r.was), twice: at };
}
