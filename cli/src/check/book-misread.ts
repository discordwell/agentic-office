// Formulas that read what their words do not mean, and give a figure that looks right: another column than the heading
// over them names, a list's total among its figures, a percent as a whole number.
import { otherColumns, percentTimes, totalsAmong, type Finding } from "@agentic-office/service/ao/check";
import type { CellModel, CellValue, WorkbookModel } from "@agentic-office/service/core/sml";
import { workedValues } from "./book-columns.ts";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Whether a count by a test may take in a cell whose value the file does not hold. */
const counts = (model: WorkbookModel): boolean =>
  model.sheets.some((s) => s.cells.rowNumbers().some((r) => s.cells.row(r).some((c) => c.formula !== null && c.cached === null && /COUNTIF\(/iu.test(c.formula.stored))));

/** The workbook with the formulas alone that the old one did not have: one that stayed while its cells moved is said as that. */
function newFormulas({ was, now }: BookLook): (c: CellModel) => boolean {
  if (was === null) return () => true;
  const old = new Set<string>();
  for (const s of was.model.sheets) for (const r of s.cells.rowNumbers()) for (const c of s.cells.row(r)) if (c.formula !== null) old.add(c.formula.stored);
  return (c) => !old.has(c.formula?.stored ?? "");
}

export async function misread(at: BookLook): Promise<Finding[]> {
  const { model } = at.now;
  const [isNew, worked] = [newFormulas(at), counts(model) ? await workedValues(at) : new Map<CellModel, CellValue>()];
  return [...otherColumns(model, isNew, cellsOn), ...totalsAmong(model, isNew, cellsOn, worked), ...percentTimes(model, isNew, cellsOn)];
}
