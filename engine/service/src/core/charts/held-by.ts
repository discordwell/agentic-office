// What the cells hold that a chart's values are read from, for a check of a chart that draws nothing: figures, words, or
// nothing at all. A cell whose formula has no value stored may come to anything, and an error is told of by itself.
import { parseA1 } from "@agentic-office/types";
import type { CellModel, WorkbookModel } from "../sml/index.ts";
import { attr, bool, kid } from "../sml/xml.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { cellPoint } from "./data.ts";
import { CHART } from "./read.ts";

export interface HeldBy {
  /** Cells that hold a figure, and how many of those stand in a hidden row or column. */
  readonly figures: number;
  readonly hidden: number;
  /** The words of cells that hold words. */
  readonly words: readonly string[];
  /** Cells that may come to a figure: a formula with no value stored, an error, a yes or no. */
  readonly unknown: number;
}

/** What the reference's cells hold; "gone" for cells or a sheet the workbook has not, null for one not read as cells. */
export function heldBy(book: WorkbookModel, ref: string): HeldBy | "gone" | null {
  if (ref.includes("#REF!")) return "gone";
  const p = parseA1(ref);
  if (!p.ok || p.sheet === null || p.sheet.includes("[")) return null;
  const sheet = book.sheets.find((s) => s.name.toLowerCase() === p.sheet?.toLowerCase());
  if (sheet === undefined) return "gone";
  const { top, bottom, left, right } = p.range;
  let [figures, hidden, unknown] = [0, 0, 0];
  const words: string[] = [];
  const each = (c: CellModel): void => {
    const v = cellPoint(c);
    if (typeof v === "number") {
      figures++;
      if (sheet.rows.get(c.at.row)?.hidden === true || sheet.cols.get(c.at.col)?.hidden === true) hidden++;
    } else if ((c.input.kind === "formula" && c.cached === null) || c.cached?.kind === "error" || c.cached?.kind === "bool") unknown++;
    else if (v !== null && v.trim() !== "") words.push(v);
  };
  for (const row of sheet.cells.rowNumbers())
    if (row >= top && row <= bottom) for (const c of sheet.cells.row(row)) if (c.at.col >= left && c.at.col <= right) each(c);
  return { figures, hidden, words, unknown };
}

/** Whether the chart states that it leaves out what stands in hidden rows and columns. */
export function leavesHidden(t: XmlTokens): boolean {
  const chart = kid(t, t.root, "chart", CHART);
  const only = chart === undefined ? undefined : kid(t, chart, "plotVisOnly", CHART);
  return only !== undefined && bool(attr(t, only, "val"), true);
}
