// What a write takes from the class: a value written into a cell with an xf other than 0 keeps it, as one written
// over a value does whatever its xf, and one written into an empty cell with xf 0 inside a region's data rows takes
// its column's dominant xf, unless the nearest value of its column in the data rows, above it or else below it, has
// xf 0. A cell the part does not hold starts from its row's style, then its column's, as Excel's typing does
// (inferred). Arm wb-noclass keeps the cell's own xf.
import type { CellAt, XfIndex } from "@agentic-office/types";
import { isFilled } from "../regions/grid.ts";
import { formatKind, type CellModel, type SheetModel } from "../sml/index.ts";
import { addressAt, type Column, type PlanContext } from "./context.ts";

export function startXf(sheet: SheetModel, at: CellAt): XfIndex {
  const c = sheet.cells.get(at.row, at.col);
  if (c !== undefined) return c.xf;
  return sheet.rows.get(at.row)?.xf ?? sheet.cols.get(at.col)?.xf ?? (0 as XfIndex);
}

export function columnXf(sheet: SheetModel, at: CellAt, col: Column): XfIndex {
  const xf = startXf(sheet, at);
  const held = isFilled(sheet.cells.get(at.row, at.col));
  if (xf !== 0 || held || !col.data || col.profile === undefined) return xf;
  return plainBeside(sheet, at, col) ? xf : col.profile.dominantXf;
}

export const writtenXf = (ctx: PlanContext, sheet: SheetModel, at: CellAt, col: Column): XfIndex =>
  ctx.classes ? columnXf(sheet, at, col) : startXf(sheet, at);

/** How far a plain neighbour is looked for past empty cells. */
const NEAR = 64;

/**
 * The nearest value of the column in the region's data rows, above the cell, or below it where none is above, has xf
 * 0: the column is plain there, as rows inserted beside it are, though most of its values show another look. Empty
 * cells between are passed over, as are the other cells one write fills at once.
 */
function plainBeside(sheet: SheetModel, at: CellAt, col: Column): boolean {
  const data = col.region?.data;
  if (data === undefined) return false;
  const near = (step: 1 | -1): CellModel | undefined => {
    for (let k = 1; k <= NEAR; k++) {
      const row = at.row + step * k;
      if (row < data.first || row > data.last) return undefined;
      const c = sheet.cells.get(row, at.col);
      if (c !== undefined && c.input.kind !== "empty") return c;
    }
    return undefined;
  };
  const c = near(-1) ?? near(1);
  return c !== undefined && c.xf === 0;
}

/**
 * A number typed in a form, as 12.5% or 07:30, written into a cell whose format is General takes that form's format,
 * as Excel gives a typed percentage or time, and the receipt says so; a cell with a format of its own keeps it.
 */
export function typedXf(ctx: PlanContext, at: CellAt, xf: XfIndex, format: string): XfIndex {
  if ((ctx.model.styles.xf(xf)?.code ?? "General") !== "General") return xf;
  ctx.notes.push({ note: "format_typed", at: addressAt(ctx.model, at), format });
  return ctx.styles.withProps(xf, { numberFormat: format });
}

/** A date written into a cell whose format shows no date gets one, as Excel gives a typed date. */
export function dateXf(ctx: PlanContext, xf: XfIndex, time: boolean): XfIndex {
  const kind = formatKind(ctx.model.styles.xf(xf)?.code ?? "General");
  if (kind === "date" || (time && kind === "time")) return xf;
  return ctx.styles.withProps(xf, { numberFormat: time ? "yyyy-mm-dd hh:mm" : "yyyy-mm-dd" });
}
