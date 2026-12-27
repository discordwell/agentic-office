// The look of a total, or of a note under a list, that is left in the middle of it: rows were written over it and on
// below, and a new cell value keeps the style of its cell. One row of the list shows bold with a line over it then.
import { cut, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { cellsOn, listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Rows of the list that stand over the one, plain. */
const OVER = 2;
/** Words from which on a text alone in its row is a note. */
const NOTE = 3;
const TOTAL = /(?<!\p{L})(?:totals?|sub-?totals?|sum|gesamt\p{L}*|summe|somme|suma|totale|totaal)(?!\p{L})/iu;
const ADDS = /^(?:SUM|SUBTOTAL|AGGREGATE|AVERAGE|COUNTA?)$/u;

const MARKS = ["bold", "in italics", "in a colour of its own", "filled", "with a line over it", "with a line under it"] as const;
type Mark = (typeof MARKS)[number];
function marksOf(model: WorkbookModel, cell: CellModel): ReadonlySet<Mark> {
  const [look, sides] = [model.styles.classOf(cell.xf), model.styles.xf(cell.xf)?.sides];
  const is: Readonly<Record<Mark, boolean>> = {
    bold: look?.font.bold === true,
    "in italics": look?.font.italic === true,
    "in a colour of its own": look?.font.color != null && !/^(?:000000|FFFFFF)$/iu.test(look.font.color),
    filled: look?.fill != null && !/^FFFFFF$/iu.test(look.fill),
    "with a line over it": sides?.top != null,
    "with a line under it": sides?.bottom != null,
  };
  return new Set(MARKS.filter((m) => is[m]));
}
const words = (c: CellModel): string => (c.input.kind === "text" && c.formula === null ? c.input.s.trim() : "");
const holds = (c: CellModel): string => c.formula?.stored ?? JSON.stringify(c.input);
const filledIn = (s: SheetModel, row: number): CellModel[] => s.cells.row(row).filter(isFilled);
const adds = (c: CellModel): boolean => c.formula?.functions.some((f) => ADDS.test(f)) === true;
/** A row that adds up those over it. */
const isTotal = (cells: readonly CellModel[]): boolean => cells.some((c) => TOTAL.test(words(c)) || adds(c));
const isNote = (cells: readonly CellModel[]): boolean => cells.length === 1 && cells.every((c) => words(c).split(/\s+/u).length >= NOTE);

interface Left {
  readonly cells: readonly CellModel[];
  readonly marks: ReadonlySet<Mark>;
  readonly was: string;
  readonly what: "total" | "note";
}

function leftIn(was: WorkbookModel, old: SheetModel, now: WorkbookModel, sheet: SheetModel): Left[] {
  const plainAt = (row: number, col: number, marks: Iterable<Mark>): boolean => {
    const c = sheet.cells.get(row, col);
    if (c === undefined || !isFilled(c)) return false;
    const own = marksOf(now, c);
    return [...marks].every((m) => !own.has(m));
  };
  return old.cells.rowNumbers().flatMap((row): Left[] => {
    const then = filledIn(old, row);
    const what = isTotal(then) ? "total" : isNote(then) ? "note" : null;
    const here = filledIn(sheet, row);
    if (what === null || row <= OVER + 1 || isTotal(here) || here.length < 2) return [];
    const under = filledIn(sheet, row + 1);
    // What stands under it is another row of the list, or the total that has it in its sum.
    if (under.length < 2) return [];
    const found = old.cells.row(row).flatMap((c): { readonly cell: CellModel; readonly marks: ReadonlySet<Mark> }[] => {
      const { col } = c.at;
      const cell = sheet.cells.get(row, col);
      if (cell === undefined || !isFilled(cell) || holds(cell) === holds(c)) return [];
      const had = marksOf(was, c);
      const marks = [...marksOf(now, cell)].filter((m) => had.has(m));
      const over = Array.from({ length: OVER }, (_, k) => row - 1 - k);
      const isAlone = marks.filter((m) => over.every((r) => plainAt(r, col, [m])) && (isTotal(under) || plainAt(row + 1, col, [m])));
      return isAlone.length === 0 ? [] : [{ cell, marks: new Set(isAlone) }];
    });
    const [first] = found;
    if (first === undefined || then.some((c) => words(c) !== "" && here.some((h) => words(h) === words(c)))) return [];
    // A row that had such a look where it stood, in its label or in the cells beside it, brought it along: rows were put in over it.
    const looked = (c: CellModel | undefined): boolean => c !== undefined && [...first.marks].some((m) => marksOf(was, c).has(m));
    const brought = here.some((h) => words(h) !== "" && old.cells.rowNumbers().some((o) => { const c = old.cells.get(o, h.at.col); return o !== row && c !== undefined && words(c) === words(h) && (looked(c) || looked(old.cells.get(o, first.cell.at.col))); }));
    if (brought) return [];
    const label = then.map(words).find((w) => w !== "") ?? "";
    return [{ cells: found.map((f) => f.cell), marks: new Set(found.flatMap((f) => [...f.marks])), was: label, what }];
  });
}

export function leftLooks({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  return [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]): Finding[] =>
    leftIn(was.model, old, now.model, sheet).map(({ cells, marks, was: label, what }) => {
      const row = cells[0]?.at.row ?? 0;
      return {
        key: `left look ${sheet.name} ${row}`,
        at: cellsOn(sheet.name, cells.map((c) => c.at)),
        seen: `${cells.length === 1 ? "shows" : "show"} ${listed(MARKS.filter((m) => marks.has(m)))} in the middle of the list, as the ${what} that stood there did${label === "" ? "" : ` ("${cut(label, 30)}")`}`,
        fix: `Give row ${row} the look of row ${row - 1} (openpyxl: cell._style = copy(sheet.cell(${row - 1}, cell.column)._style))`,
        rank: 2,
      };
    }),
  );
}
