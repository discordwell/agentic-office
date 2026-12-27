// Formulas that read what their words do not mean, and give a figure that looks right: another column than the heading
// over them names, a list's total among its figures, a percent as a whole number, the row under the one they find, cells
// that show nothing among those counted, nothing at all where that shows as a 0, hours for parts of a day, or a text for a number.
import { bandsOpen, countsAmiss, daysOff, drifting, findsNone, firstDays, hoursAmiss, neverSo, otherColumns, partsOfLists, percentTimes, rangesApart, ratesApart, rateTotals, takenFor, totalsAmong, type Finding } from "@agentic-office/service/ao/check";
import { formatKind, type CellModel, type CellValue, type WorkbookModel } from "@agentic-office/service/core/sml";
import { codeOf, workedValues } from "./book-columns.ts";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Whether a finder may need a value that the file does not hold: that of a cell counted by a test, looked for, put to a mean, shown as a day or as hours, or one less another. */
const counts = (model: WorkbookModel): boolean =>
  model.sheets.some((s) => s.cells.rowNumbers().some((r) => s.cells.row(r).some((c) => c.formula !== null && c.cached === null && (["date", "time"].includes(formatKind(codeOf(model, c))) || /IFS?\(|IF(?:ERROR|NA)\(|XLOOKUP\(|DAYS\(|^\s*(?:SUM|AVERAGE|COUNTA?)\(|^\s*[A-Z$]+\d+\s*-\s*[A-Z$]+\d+\s*$/iu.test(c.formula.stored)))));

/** The workbook with the formulas alone that the old one did not have: one that stayed while its cells moved is said as that. */
function newFormulas({ was, now }: BookLook): (c: CellModel) => boolean {
  if (was === null) return () => true;
  const old = new Set<string>();
  for (const s of was.model.sheets) for (const r of s.cells.rowNumbers()) for (const c of s.cells.row(r)) if (c.formula !== null) old.add(c.formula.stored);
  return (c) => !old.has(c.formula?.stored ?? "");
}

/** The words of cells that the old workbook had nowhere. */
function newTexts({ was }: BookLook): (c: CellModel) => boolean {
  if (was === null) return () => true;
  const old = new Set(was.model.sheets.flatMap((s) => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).flatMap((c) => (c.input.kind === "text" ? [c.input.s] : [])))));
  return (c) => c.input.kind === "text" && !old.has(c.input.s);
}

export async function misread(at: BookLook): Promise<Finding[]> {
  const { model } = at.now;
  const [isNew, worked] = [newFormulas(at), counts(model) ? await workedValues(at) : new Map<CellModel, CellValue>()];
  return [
    ...otherColumns(model, isNew, cellsOn),
    ...totalsAmong(model, isNew, cellsOn, worked),
    ...percentTimes(model, isNew, cellsOn),
    ...ratesApart(model, isNew, newTexts(at), cellsOn),
    ...rangesApart(model, isNew, cellsOn),
    ...findsNone(model, isNew, cellsOn, worked),
    ...rateTotals(model, isNew, cellsOn, worked),
    ...countsAmiss(model, isNew, cellsOn, worked),
    ...bandsOpen(model, isNew, cellsOn, worked),
    ...firstDays(model, isNew, cellsOn, worked),
    ...drifting(model, isNew, cellsOn),
    ...partsOfLists(model, at.was?.model ?? null, isNew, cellsOn),
    ...hoursAmiss(model, isNew, cellsOn, worked),
    ...takenFor(model, isNew, cellsOn, worked),
    ...neverSo(model, isNew, cellsOn, worked),
    ...daysOff(model, isNew, cellsOn, worked),
  ];
}
