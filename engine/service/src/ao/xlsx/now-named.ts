// The name the saved book gives a sheet that a save's edits name as the folder laid it out: a rename in book.md that
// the same save made gives the sheet another, and a receipt names its cells as the file now does.
import type { WorkbookModel } from "../../core/sml/index.ts";

/** Each sheet's name in `after`, found by its key in `before`; the name itself for a sheet `before` lacks. */
export function nowNamed(before: WorkbookModel, after: WorkbookModel): (sheet: string) => string {
  return (sheet) => {
    const key = before.sheets.find((s) => s.name === sheet)?.key;
    return after.sheets.find((s) => key !== undefined && s.key === key)?.name ?? sheet;
  };
}
