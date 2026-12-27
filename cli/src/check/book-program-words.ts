// Cells of a workbook that show how a program writes a value and not how a person does: "['Larch', 'Lowe']", "nan",
// "datetime.date(2026, 1, 5)", "Pier A\\nPier B". One line a workbook. A sheet about such code means it, and so does a cell
// in a face for code; what the old file showed anywhere is its owner's.
import { CODE_FACE, aboutMarkup, lessMeant, listed, markupOf, type Finding, type Markup } from "@agentic-office/service/ao/check";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { blocksOf, numeric } from "./book-columns.ts";
import { cellsOn } from "./book-places.ts";
import { once, type BookLook } from "./parts.ts";
import { LEFT, MENDS, namedMarkup } from "./word-markup.ts";

/** Figures in a column that make a "None" among them no answer of a person's. */
const FIGURES = 3;
const NAMED = 2;
/** Texts of the old file with tags or Markdown's marks from which on they are its own way to write. */
const OWN = 3;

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
interface Place extends Markup {
  readonly cell: CellModel;
}
/** Where nothing was taken, "None" may be what somebody asked for. */
const ANSWER = "Write the value there, leave the cell empty, or leave the word where it is meant";
/** A day is no text in a sheet. */
const DAY = "Write each as a date (openpyxl: a datetime.date, not a string), in the number format of a day";

/** Whether a place stands for an entry of the workbook's own by its name, as "${owner}" does where a survey asks for "owner" in a cell. */
const isReference = ({ kind, words }: Markup, model: WorkbookModel): boolean => {
  const name = kind === "places" ? /^\$\{(\w+)\}$/u.exec(words)?.[1] : undefined;
  return name !== undefined && model.sheets.some((s) => cellsOf(s).some((c) => typed(c)?.trim() === name));
};

function placesOn(model: WorkbookModel, sheet: SheetModel, had: ReadonlySet<string>): readonly Place[] {
  const cells = cellsOf(sheet);
  if (aboutMarkup(sheet.name) || cells.some((c) => aboutMarkup(typed(c) ?? ""))) return [];
  const block = blocksOf(sheet);
  const places = cells.flatMap((cell): Place[] => {
    const text = typed(cell)?.trim() ?? "";
    if (text === "" || had.has(text) || CODE_FACE.test(model.styles.classOf(cell.xf)?.font.name ?? "")) return [];
    const none = text === NONE && amongFigures(model, sheet, cell, block(cell.at.row));
    const marks: readonly Markup[] = none ? [{ kind: "empty", words: text }] : markupOf(text, true).filter((m) => !isReference(m, model));
    return marks.map((m) => ({ ...m, cell }));
  });
  return lessMeant(places, cells.map((c) => typed(c) ?? ""));
}

interface On {
  readonly sheet: SheetModel;
  readonly marks: readonly Place[];
}
/** The marks of the sheets in one finding. */
function finding(key: string, all: readonly On[]): Finding[] {
  const on = all.flatMap(({ sheet, marks }) => (marks.length === 0 ? [] : [{ sheet, cells: [...new Set(marks.map((p) => p.cell.at))] }]));
  const marks = all.flatMap((s) => s.marks);
  if (marks.length === 0) return [];
  const cells = on.reduce((n, s) => n + s.cells.length, 0);
  const kinds = [...new Set(marks.map((m) => m.kind))];
  const more = on.slice(NAMED).reduce((n, s) => n + s.cells.length, 0);
  return [{
    key,
    at: `${on.slice(0, NAMED).map((s) => cellsOn(s.sheet.name, s.cells)).join(", ")}${more > 0 ? ` and ${more} more on other sheets` : ""}`,
    seen: `${cells === 1 ? "a cell shows" : `${cells} cells show`} ${listed(kinds.map((k) => LEFT[k]))}: ${namedMarkup(marks)}`,
    fix: kinds.map((k) => (k === "midnights" ? DAY : k === "empty" && marks.some((m) => m.words === NONE) ? ANSWER : MENDS[k])).join(". "),
    rank: 1,
  }];
}

/** The cells that show a program's own way to write, but those the old file showed so; garbled letters, which nobody can mean, by themselves. */
export function programWords({ was, now }: BookLook): Finding[] {
  // A "None" of the old file's is a person's answer or a program's by the cells around it.
  const had = new Set((was?.model.sheets ?? []).flatMap((s) => cellsOf(s).map((c) => typed(c)?.trim() ?? "")).filter((t) => t !== NONE));
  if (was?.model.sheets.some((s) => placesOn(was.model, s, had).some((p) => typed(p.cell)?.trim() === NONE)) === true) had.add(NONE);
  // An export whose days all stand so goes on with them, and a sheet of texts for a web page with their tags.
  const olds = once(() => Map.groupBy([...had].flatMap((t) => [...new Set(markupOf(t, true).map((m) => m.kind))]), (kind) => kind));
  const isOwn = (kind: Markup["kind"]): boolean => (olds().get(kind)?.length ?? 0) >= (kind === "midnights" ? 1 : kind === "codes" || kind === "markdown" ? OWN : Number.POSITIVE_INFINITY);
  const on = now.model.sheets.map((sheet): On => ({ sheet, marks: placesOn(now.model, sheet, had).filter((p) => !isOwn(p.kind)) }));
  const only = (isGarbled: boolean): On[] => on.map((s) => ({ ...s, marks: s.marks.filter((m) => (m.kind === "garbled") === isGarbled) }));
  return [...finding("garbled letters", only(true)), ...finding("program words", only(false))];
}
