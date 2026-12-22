// A cell left without a value on purpose: a chart draws no point for #N/A, so a formula gives it by NA() where there
// is no figure. That is no fault of the cell, though the same error out of a lookup is.
import type { CellModel } from "../../core/sml/index.ts";

export const isGap = (cell: CellModel | undefined, error: string): boolean =>
  error === "#N/A" && cell?.formula?.functions.includes("NA") === true;
/** The same where the formula gives a value too, for the cells that have one. */
export const isGapAmongValues = (cell: CellModel | undefined, error: string): boolean =>
  isGap(cell, error) && (cell?.formula?.functions.length ?? 0) > 1;
