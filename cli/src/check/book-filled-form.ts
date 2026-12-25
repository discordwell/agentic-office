// Figures that a change put into empty cells of a list, without the number format that the others of their column have:
// 385.2 among 385.20, 2423 among 2,423.
import { colsNow, rowsNow, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled, shownText } from "@agentic-office/service/core/regions";
import { formatKind, type CellModel, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters } from "@agentic-office/types";
import { blocksOf, codeOf, numeric, plain } from "./book-columns.ts";
import { cellsOn, listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Figures of one form above and below it that make a cell one of their list, and no heading or count beside it. */
const ABOVE = 3;
const BELOW = 2;
/** Places named: which cells were empty is seen nowhere on the sheet. */
const PLACES = 12;

const figure = (c: CellModel): boolean => (c.formula === null ? c.input.kind === "number" : c.cached?.kind === "number");

/** The figures of the new sheet in rows that the old one had, at cells that were empty there. */
function filledIn(old: SheetModel, sheet: SheetModel): CellModel[] {
  const rows = rowsNow(old, sheet);
  const from = new Map([...colsNow(old, sheet, rows).now].map(([a, b]) => [b, a] as const));
  return [...rows.now].flatMap(([r, row]) => {
    if (!old.cells.row(r).some(isFilled)) return [];
    return sheet.cells.row(row).filter((c) => {
      const was = old.cells.get(r, from.get(c.at.col) ?? c.at.col);
      return figure(c) && (was === undefined || !isFilled(was));
    });
  });
}

interface Bare {
  readonly cell: CellModel;
  readonly shows: string;
  readonly would: string;
  readonly code: string;
}

function bareIn(model: WorkbookModel, sheet: SheetModel, filled: readonly CellModel[]): Bare[] {
  const block = blocksOf(sheet);
  const own = new Set(filled);
  return filled.flatMap((cell): Bare[] => {
    if (!plain(codeOf(model, cell))) return [];
    const { row, col } = cell.at;
    const [first, last] = block(row);
    const numbers = (from: number, to: number): CellModel[] =>
      sheet.cells.rowNumbers().flatMap((r) => {
        const c = r >= from && r <= to ? sheet.cells.get(r, col) : undefined;
        return c !== undefined && !own.has(c) && numeric(model, c) ? [c] : [];
      });
    const [above, below] = [numbers(first, row - 1), numbers(row + 1, last)];
    const code = codeOf(model, above.at(-1) ?? cell);
    if (above.length < ABOVE || below.length < BELOW || !["number", "currency"].includes(formatKind(code))) return [];
    const as = (c: CellModel): string => shownText({ ...cell, xf: c.xf }, model).shown;
    const [shows, would] = [as(cell), as(above.at(-1) ?? cell)];
    return shows === would || [...above, ...below].some((c) => as(c) !== would) ? [] : [{ cell, shows, would, code }];
  });
}

/** One line for a sheet, with the format of each column. */
function finding(sheet: SheetModel, all: readonly Bare[]): Finding[] {
  const [one] = all;
  if (one === undefined) return [];
  const many = all.length > 1;
  const codes = new Map(all.map((b) => [b.code, columnLetters(b.cell.at.col)] as const));
  const named = [...codes].map(([code, col]) => `\`${code}\`${codes.size > 1 ? ` in ${col}` : ""}`);
  return [{
    key: `filledform ${sheet.name} ${one.shows}`,
    at: cellsOn(sheet.name, all.map((b) => b.cell.at), PLACES),
    seen: `${many ? "figures put into empty cells without the number format of the others in their column" : "a figure put into an empty cell without the number format of the others in its column"}: ${columnLetters(one.cell.at.col)}${one.cell.at.row} shows "${one.shows}" and would show "${one.would}" with it`,
    fix: `Give ${many ? "them their" : "it its"} column's format, ${listed(named)}`,
    rank: 2,
  }];
}

export function filledPlain({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  return [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) => finding(sheet, bareIn(now.model, sheet, filledIn(old, sheet))));
}
