// The line new lines take their looks from: the one before them, as Excel's own insert does, but under a block's header
// or a section's bold or filled label the first row of data below, as the new rows are rows of that data and a header's
// bold, fill and border are not theirs.
import { isFilled, valueOf } from "../regions/grid.ts";
import type { CellModel, SheetModel, StyleTable } from "../sml/index.ts";
import type { Block } from "./fill.ts";
import { topOf } from "./widen.ts";

type Span = readonly [number, number];

const filledIn = (sheet: SheetModel, [left, right]: Span, row: number): CellModel[] =>
  sheet.cells.row(row).filter((c) => c.at.col >= left && c.at.col <= right && isFilled(c));

/** Whether a cell totals rows under its own: a formula that reads some of them and no row above its own. */
function totalsBelow(sheet: SheetModel, c: CellModel): boolean {
  const tops = (c.formula?.refs ?? []).flatMap((r) =>
    (r.kind === "cell" || r.kind === "range") && (r.sheet ?? sheet.key) === sheet.key ? [r.range.top] : [],
  );
  return tops.some((t) => t > c.at.row) && tops.every((t) => t >= c.at.row);
}

/**
 * Whether the row labels a section among the block's columns: one text, set apart by bold or a fill, alone or beside
 * the section's totals.
 */
function labels(sheet: SheetModel, styles: StyleTable, cols: Span, row: number): boolean {
  const [one, ...rest] = filledIn(sheet, cols, row);
  if (one === undefined || cols[0] === cols[1] || valueOf(one)?.kind !== "text") return false;
  if (!rest.every((c) => totalsBelow(sheet, c))) return false;
  const look = styles.classOf(one.xf);
  return look?.font.bold === true || look?.fill != null;
}

/** The line, in the coordinates the batch leaves, whose looks a block's new lines take; null at line 1. */
export function looksLine(
  sheet: SheetModel | undefined,
  styles: StyleTable,
  b: Omit<Block, "looks">,
): number | null {
  const r = b.region;
  if (sheet === undefined || b.before === null || b.insert.axis !== "rows" || r === null) return b.before;
  const [left, right] = [b.place(r.range.left), b.place(r.range.right)];
  const end = b.cell({ sheet: r.sheet, row: r.data.last, col: r.range.left })?.row;
  if (left === null || right === null || end === undefined) return b.before;
  const cols: Span = [left, right];
  if (!topOf(r, b.insert) && !labels(sheet, styles, cols, b.before)) return b.before;
  const least = Math.min(2, right - left + 1);
  for (let row = b.last + 1; row <= end; row++)
    if (filledIn(sheet, cols, row).length >= least && !labels(sheet, styles, cols, row)) return row;
  return b.before;
}
