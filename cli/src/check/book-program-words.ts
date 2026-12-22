// Cells of a workbook that show how a program writes a value and not how a person does: "['Larch', 'Lowe']", "nan",
// "datetime.date(2026, 1, 5)", "Pier A\\nPier B". One line a workbook. A sheet about such code means it, and so does a cell
// in a face for code; what the old file showed anywhere is its owner's.
import { aboutMarkup, listed, markupOf, type Finding, type Markup } from "@agentic-office/service/ao/check";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { blocksOf, numeric } from "./book-columns.ts";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";
import { LEFT, MENDS, namedMarkup } from "./word-markup.ts";

/** Figures in a column that make a "None" among them no answer of a person's. */
const FIGURES = 3;
const NAMED = 2;
const CODE_FACE = /courier|consol|mono|menlo|monaco|lucida sans typewriter/iu;

const typed = (c: CellModel): string | null => (c.formula === null && c.input.kind === "text" ? c.input.s : null);
const cellsOf = (sheet: SheetModel): CellModel[] => sheet.cells.rowNumbers().flatMap((r) => [...sheet.cells.row(r)]);

/** Whether the other cells of a "None"'s column, under its heading, are figures. */
function amongFigures(model: WorkbookModel, sheet: SheetModel, { at }: CellModel, [first, last]: readonly [number, number]): boolean {
  let figures = 0;
  for (let row = first; row <= last; row++) {
    const c = sheet.cells.get(row, at.col);
    if (c === undefined || typed(c) === NONE) continue;
    if (numeric(model, c)) figures++;
    else if (typed(c) !== null && figures > 0) return false;
  }
  return figures >= FIGURES;
}

const NONE = "None";
interface Place {
  readonly cell: CellModel;
  readonly marks: readonly Markup[];
}

function placesOn(model: WorkbookModel, sheet: SheetModel, had: ReadonlySet<string>): Place[] {
  const cells = cellsOf(sheet);
  if (aboutMarkup(sheet.name) || cells.some((c) => aboutMarkup(typed(c) ?? ""))) return [];
  const block = blocksOf(sheet);
  return cells.flatMap((cell): Place[] => {
    const text = typed(cell)?.trim() ?? "";
    if (text === "" || had.has(text) || CODE_FACE.test(model.styles.classOf(cell.xf)?.font.name ?? "")) return [];
    const none = text === NONE && amongFigures(model, sheet, cell, block(cell.at.row));
    const marks: readonly Markup[] = none ? [{ kind: "empty", words: text }] : markupOf(text, true);
    return marks.length === 0 ? [] : [{ cell, marks }];
  });
}

/** The cells that show a program's own way to write, but those the old file showed so. */
export function programWords({ was, now }: BookLook): Finding[] {
  // A "None" of the old file's is a person's answer or a program's by the cells around it.
  const had = new Set((was?.model.sheets ?? []).flatMap((s) => cellsOf(s).map((c) => typed(c)?.trim() ?? "")).filter((t) => t !== NONE));
  if (was?.model.sheets.some((s) => placesOn(was.model, s, had).some((p) => typed(p.cell)?.trim() === NONE)) === true) had.add(NONE);
  const on = now.model.sheets.flatMap((sheet) => {
    const places = placesOn(now.model, sheet, had);
    return places.length === 0 ? [] : [{ sheet, places }];
  });
  const all = on.flatMap((s) => s.places);
  if (all.length === 0) return [];
  const marks = all.flatMap((p) => p.marks);
  const kinds = [...new Set(marks.map((m) => m.kind))];
  const more = on.slice(NAMED).reduce((n, s) => n + s.places.length, 0);
  return [{
    key: "program words",
    at: `${on.slice(0, NAMED).map((s) => cellsOn(s.sheet.name, s.places.map((p) => p.cell.at))).join(", ")}${more > 0 ? ` and ${more} more on other sheets` : ""}`,
    seen: `${all.length === 1 ? "a cell shows" : `${all.length} cells show`} ${listed(kinds.map((k) => LEFT[k]))}: ${namedMarkup(marks)}`,
    fix: kinds.map((k) => MENDS[k]).join(". "),
    rank: 1,
  }];
}
