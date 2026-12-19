// What a write takes from the class: a value written into a cell with an xf other than 0 keeps
// it, and one written into a cell with xf 0 inside a region's data rows takes its column's dominant xf, unless the
// cell right above holds a value with xf 0. A cell the part does not hold starts from its row's style, then its
// column's, as Excel's typing does (inferred). Arm wb-noclass keeps the cell's own xf.
import type { CellAt, XfIndex } from "@agentic-office/types";
import { formatKind, type SheetModel } from "../sml/index.ts";
import type { Column, PlanContext } from "./context.ts";

export function startXf(sheet: SheetModel, at: CellAt): XfIndex {
  const c = sheet.cells.get(at.row, at.col);
  if (c !== undefined) return c.xf;
  return sheet.rows.get(at.row)?.xf ?? sheet.cols.get(at.col)?.xf ?? (0 as XfIndex);
}

export function writtenXf(ctx: PlanContext, sheet: SheetModel, at: CellAt, col: Column): XfIndex {
  const xf = startXf(sheet, at);
  if (!ctx.classes || xf !== 0 || !col.data || col.profile === undefined) return xf;
  return plainAbove(sheet, at, col) ? xf : col.profile.dominantXf;
}

/**
 * The cell right above, in the region's data rows, holds a value with xf 0: the column is plain there, as a row
 * inserted under it is, though most of the column's values show another look.
 */
function plainAbove(sheet: SheetModel, at: CellAt, col: Column): boolean {
  const first = col.region?.data.first;
  if (first === undefined || at.row - 1 < first) return false;
  const c = sheet.cells.get(at.row - 1, at.col);
  return c !== undefined && c.xf === 0 && c.input.kind !== "empty";
}

/** A date written into a cell whose format shows no date gets one, as Excel gives a typed date. */
export function dateXf(ctx: PlanContext, xf: XfIndex, time: boolean): XfIndex {
  const kind = formatKind(ctx.model.styles.xf(xf)?.code ?? "General");
  if (kind === "date" || (time && kind === "time")) return xf;
  return ctx.styles.withProps(xf, { numberFormat: time ? "yyyy-mm-dd hh:mm" : "yyyy-mm-dd" });
}
