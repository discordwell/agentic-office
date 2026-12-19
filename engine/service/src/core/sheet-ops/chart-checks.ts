// The checks of a chart op before it is written: a series is one line of cells, a number format parses, a pie takes
// no axes, and an edit or a delete names a chart by its number and title.
import type { RefusalReason } from "@agentic-office/contracts";
import { foldLookalikes } from "@agentic-office/contracts/fold";
import type { ChartKind, ChartOp, ChartSeriesIn, RangeAt } from "@agentic-office/types";
import type { ChartModel, SheetModel } from "../sml/index.ts";
import { formatProblem } from "./format.ts";

export type Failed = { readonly reason: RefusalReason; readonly index: number };

export const bad = (index: number, path: string, problem: string, expected: string): Failed => ({
  reason: { code: "invalid_input", issues: [{ path, problem, expected, didYouMean: null }] },
  index,
});
const folded = (s: string): string => foldLookalikes(s.trim()).folded.toLowerCase();
const oneLine = (r: RangeAt): boolean => r.top === r.bottom || r.left === r.right;

/** A number format that does not parse, axes on a pie, which has none, or stacking where series do not stack. */
export function finishProblem(
  index: number,
  kind: ChartKind,
  op: Extract<ChartOp, { op: "add_chart" | "edit_chart" }>,
): Failed | null {
  if (kind === "pie" && (op.axes !== undefined || op.numberFormat != null))
    return bad(index, "axes", "a pie has no axes", "no axes and no numberFormat for a pie");
  if (kind === "pie" && op.tickLabels !== undefined)
    return bad(index, "tickLabels", "a pie has no axis labels", "no axis labels for a pie");
  if (op.firstAt !== undefined && kind !== "bar")
    return bad(index, "firstAt", `a ${kind} chart has no first bar to put at an end`, "a bar chart");
  if (op.stack != null && kind !== "column" && kind !== "bar" && kind !== "area")
    return bad(
      index,
      "stack",
      `a ${kind} chart's series do not stack`,
      "a column, bar or area chart",
    );
  const code = op.numberFormat == null ? null : formatProblem(op.numberFormat);
  return code === null
    ? null
    : bad(
        index,
        "numberFormat",
        `${code.problem} at position ${code.position}`,
        "a number format code such as $#,##0",
      );
}

/** Problems with a series list as the request gave it, at `path`; null when every series is one line of cells. */
export function seriesProblem(
  index: number,
  series: readonly ChartSeriesIn[],
  categories: RangeAt | null,
): Failed | null {
  if (series.length === 0)
    return bad(index, "series", "a chart needs one series at least", "series with values");
  for (const [k, s] of series.entries())
    if (!oneLine(s.values))
      return bad(
        index,
        `series[${k}].values`,
        "a series' values are one row or one column of cells",
        "such as C4:C9",
      );
  if (categories !== null && !oneLine(categories))
    return bad(
      index,
      "categories",
      "categories are one row or one column of cells",
      "such as A4:A9",
    );
  return null;
}

/** The places of the categories a chart marks, or why it cannot mark them. */
export function markedOf(
  index: number,
  op: Extract<ChartOp, { op: "add_chart" }>,
  categories: readonly string[],
): number[] | Failed {
  if (op.mark === undefined) return [];
  if (op.kind !== "bar" && op.kind !== "column")
    return bad(index, "mark", `a ${op.kind} chart has no bars to mark`, "a bar or column chart");
  const folded = categories.map((c) => c.trim().toLowerCase());
  const out: number[] = [];
  for (const m of op.mark) {
    const at = folded.indexOf(m.trim().toLowerCase());
    if (at < 0)
      return bad(
        index,
        "mark",
        `"${m}" is not one of the chart's categories`,
        categories.slice(0, 20).join(", "),
      );
    out.push(at);
  }
  return out;
}

const listed = (sheet: SheetModel): string =>
  sheet.charts.length === 0
    ? `${sheet.name} has no chart`
    : `${sheet.name} has ${sheet.charts.map((c) => `chart ${c.n} "${c.title ?? "untitled"}"`).join(", ")}`;

/** The chart an edit or a delete names, checked against its title; a refusal when the number or the title is wrong. */
export function named(
  sheet: SheetModel,
  op: Extract<ChartOp, { chart: number }>,
  index: number,
): ChartModel | Failed {
  const chart = sheet.charts[op.chart - 1];
  if (chart === undefined)
    return bad(
      index,
      "chart",
      `${listed(sheet)}, so no chart ${op.chart}`,
      "a chart number a read lists",
    );
  if (folded(op.expect) !== folded(chart.title ?? "untitled"))
    return bad(
      index,
      "expect",
      `chart ${op.chart} is "${chart.title ?? "untitled"}", not "${op.expect}"; ${listed(sheet)}`,
      "the chart's title as a read shows it",
    );
  if (chart.kind === null)
    return bad(
      index,
      "chart",
      `chart ${op.chart} "${chart.title ?? "untitled"}" is kept as it is: ${chart.why ?? "this version does not edit it"}`,
      "tell the user; this version cannot change that chart",
    );
  return chart;
}
