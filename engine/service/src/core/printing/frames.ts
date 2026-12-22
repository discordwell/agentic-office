// The cells a chart or a picture covers on a page: one held by its two corners those between them, one held by a corner
// and a size, as openpyxl writes every one, as many columns and rows as that size takes at their widths and heights.
import type { Area } from "@agentic-office/types";
import type { ChartModel, SheetModel } from "../sml/index.ts";
import { columnPoints } from "./measure.ts";

const ROW_PT = 15;
/** The last line a frame's edge lies on or all but reaches is not one it covers. */
const EDGE = 0.5;

/** The last line of those from `first` that a length of `points` reaches into. */
function reach(first: number, points: number, size: (n: number) => number): number {
  let [n, left] = [first, points - size(first)];
  while (left > EDGE && n < first + 2000) left -= size(++n);
  return n;
}

export function frameArea(sheet: SheetModel, { at, size }: Pick<ChartModel, "at" | "size">): Area | null {
  if (at === null || size === undefined) return at;
  const height = (r: number): number => {
    const row = sheet.rows.get(r);
    return row?.hidden === true ? 0 : (row?.size ?? sheet.defaultHeight ?? ROW_PT);
  };
  return { ...at, right: reach(at.left, size.right, (c) => columnPoints(sheet, c)), bottom: reach(at.top, size.down, height) };
}
