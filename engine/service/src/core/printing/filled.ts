// The print area that leaves out the empty pages a sheet ends with, those of rows that hold only a look, a table's empty
// rows or formulas that show nothing yet: the columns it prints, from its first row to the last row of the last page
// down that shows a value, a chart or a colour of its grid, as the program that puts the fewest rows on a page lays it.
import type { Area } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { shownText } from "../regions/shown.ts";
import { emptyPages, type Band } from "./empty.ts";
import { printEstimate } from "./estimate.ts";
import { printArea } from "./extent.ts";

export interface Filled {
  readonly area: Area;
  /** The pages down past it, by number, and the rows with no value that print them, from the last value on. */
  readonly pages: Band;
  readonly rows: Band;
}

/** Whether a row from `first` on shows a value: a sheet filled to its last page is told so without a look at the rest. */
function filledFrom(model: WorkbookModel, sheet: SheetModel, first: number): boolean {
  return sheet.cells
    .rowNumbers()
    .some((r) => r >= first && sheet.cells.row(r).some((c) => shownText(c, model).shown.trim() !== ""));
}

/**
 * null where the last page down shows something, no page does, the sheet's print area is no one range, or it is fitted
 * to a number of pages down, which its rows then set the size of.
 */
export function filledPages(model: WorkbookModel, sheet: SheetModel): Filled | null {
  if (sheet.print.page.tall !== null) return null;
  const e = printEstimate(model, sheet);
  const [first, last] = [e.rowsDown[0], e.rowsDown.at(-1)];
  const [left, right] = [e.across[0]?.first ?? 1, e.across.at(-1)?.last ?? 1];
  if (first === undefined || last === undefined || first === last) return null;
  if (sheet.print.page.area !== null && printArea(sheet)?.parts.length !== 1) return null;
  if (filledFrom(model, sheet, last.first)) return null;
  const rows = emptyPages(model, sheet).rows.at(-1);
  if (rows === undefined || rows.last !== e.bottom || rows.first === first.first) return null;
  const page = (down: readonly Band[]): Band | undefined => down.find((p) => rows.first - 1 <= p.last);
  const [shown, whole] = [page(e.rowsDown), page(e.wholeDown)];
  if (shown === undefined || whole === undefined || shown === last) return null;
  return {
    area: { top: first.first, left, bottom: Math.min(shown.last, whole.last), right },
    pages: { first: e.rowsDown.indexOf(shown) + 2, last: e.rowsDown.length },
    rows,
  };
}
