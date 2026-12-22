// A formula the save wrote that only carries on the one above it, as a column's on rows added at its end: the receipt
// names the cell whose formula it is, which the sheet's range line shows, and says a formula whole where it is another.
import { linesMoved, newLine, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, parseA1, type Area } from "@agentic-office/types";

/** The cell above whose formula an edit's first cell goes on with, "D9"; null where the save wrote another there. */
export type Carried = (e: SheetEdit) => string | null;

const isFormula = (e: SheetEdit): boolean =>
  e.kind === "fill" || (e.kind === "set" && typeof e.value === "string" && e.value.startsWith("="));

function areaOf(e: SheetEdit): Area | null {
  const p = e.kind === "fill" ? parseA1(e.range) : e.kind === "set" ? parseA1(e.at) : null;
  return p?.ok === true ? p.range : null;
}

/** A cell's formula in words that read the same wherever it is filled to; null for one that is not read, or spills. */
export const formulaAt = (s: SheetModel, row: number, col: number): string | null => {
  const f = s.cells.get(row, col)?.formula;
  return f?.parsed === true && f.spill === null ? f.relative : null;
};

/**
 * Of the edits a save wrote, in the saved book `after`, which names each sheet as `named` does. On a sheet whose rows or
 * columns the save moved, a line's own addresses are not the file's, so its formulas are said whole.
 */
export function carriedOnce(
  written: readonly SheetEdit[],
  after: WorkbookModel,
  named: (sheet: string) => string,
): Carried {
  const wrote = new Set<string>();
  for (const e of written) {
    const a = isFormula(e) && "sheet" in e ? areaOf(e) : null;
    if (a === null || !("sheet" in e)) continue;
    for (let row = a.top; row <= a.bottom; row++)
      for (let col = a.left; col <= a.right; col++) wrote.add(`${e.sheet}!${row}:${col}`);
  }
  // Each written cell's row its formula goes on from, so that a long column is walked once.
  const from = new Map<string, number>();
  return (e) => {
    const a = isFormula(e) && !newLine(e) ? areaOf(e) : null;
    if (a === null || !("sheet" in e) || linesMoved(written, e.sheet).length > 0) return null;
    const sheet = after.sheets.find((s) => s.name === named(e.sheet));
    const own = sheet === undefined ? null : formulaAt(sheet, a.top, a.left);
    if (sheet === undefined || own === null) return null;
    let row = a.top;
    while (row > 1 && wrote.has(`${e.sheet}!${row}:${a.left}`) && formulaAt(sheet, row - 1, a.left) === own)
      row = from.get(`${e.sheet}!${row - 1}:${a.left}`) ?? row - 1;
    from.set(`${e.sheet}!${a.top}:${a.left}`, row);
    return row === a.top ? null : `${columnLetters(a.left)}${row}`;
  };
}
