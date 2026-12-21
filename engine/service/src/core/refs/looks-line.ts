// The line new lines take their looks from: the one before them, as Excel's own insert does, but under a block's header
// or a section's bold or filled label the first row of data below, as the new rows are rows of that data and a header's
// bold, fill and border are not theirs.
import { isFilled, valueOf } from "../regions/grid.ts";
import type { SheetModel, StyleTable } from "../sml/index.ts";
import type { Block } from "./fill.ts";
import { topOf } from "./widen.ts";

/** Whether the row holds one text alone among the block's columns, set apart by bold or a fill: a section's label. */
function labels(sheet: SheetModel, styles: StyleTable, cols: readonly [number, number], row: number): boolean {
  const cells = sheet.cells.row(row).filter((c) => c.at.col >= cols[0] && c.at.col <= cols[1] && isFilled(c));
  const [one] = cells;
  if (one === undefined || cells.length > 1 || cols[0] === cols[1] || valueOf(one)?.kind !== "text") return false;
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
  if (!topOf(r, b.insert) && !labels(sheet, styles, [left, right], b.before)) return b.before;
  const least = Math.min(2, right - left + 1);
  for (let row = b.last + 1; row <= end; row++) {
    const filled = sheet.cells.row(row).filter((c) => c.at.col >= left && c.at.col <= right && isFilled(c));
    if (filled.length >= least) return row;
  }
  return b.before;
}
