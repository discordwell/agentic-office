// Totals put into an empty column beside one whose totals are bold, and left plain: a script fills in this year's figures
// beside last year's and gives them a number format, and no more. Said only where the file set the cell beside bold with
// the row's name, its formula is the same one a column on, and the column's other figures look as those beside them do.
import { colsNow, rowsNow, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters } from "@agentic-office/types";
import { cellsOn, placesOf } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Plain figures of the column beside plain ones, from which on it is one like the column beside it. */
const FIGURES = 2;
/** Totals named one by one. */
const NAMED = 4;

interface Put {
  readonly cell: CellModel;
  readonly beside: CellModel;
}
const isFigure = (c: CellModel | undefined): c is CellModel => c !== undefined && isFilled(c) && (c.formula !== null || c.input.kind === "number");

/** The plain totals of a sheet's columns that were empty beside the cells they are like, by column. */
function plainOn(was: WorkbookModel, old: SheetModel, now: WorkbookModel, sheet: SheetModel): Put[][] {
  if (sheet.kind !== "worksheet") return [];
  const rows = rowsNow(old, sheet);
  const cols = colsNow(old, sheet, rows).now;
  const [rowWas, colWas] = [new Map([...rows.now].map(([o, n]) => [n, o] as const)), new Map([...cols].map(([o, n]) => [n, o] as const))];
  const before = (c: CellModel): CellModel | undefined => {
    const [row, col] = [rowWas.get(c.at.row), colWas.get(c.at.col)];
    return row === undefined || col === undefined ? undefined : old.cells.get(row, col);
  };
  const isBold = (c: CellModel): boolean => now.styles.classOf(c.xf)?.font.bold === true;
  const wasBold = (c: CellModel | undefined): boolean => c !== undefined && was.styles.classOf(c.xf)?.font.bold === true;
  const put = sheet.cells.rowNumbers().flatMap((row): Put[] => {
    const cells = [...sheet.cells.row(row)];
    return cells.filter(isFigure).flatMap((cell): Put[] => {
      const stood = before(cell);
      if (stood !== undefined && isFilled(stood)) return [];
      const beside = [cell.at.col + 1, cell.at.col - 1].map((col) => sheet.cells.get(row, col)).find((c) => { const o = c === undefined ? undefined : before(c); return isFigure(c) && o !== undefined && isFilled(o); });
      return beside === undefined ? [] : [{ cell, beside }];
    });
  });
  const isPlainTotal = ({ cell, beside }: Put): boolean => {
    const name = [...sheet.cells.row(cell.at.row)].find(isFilled);
    return !isBold(cell) && wasBold(before(beside)) && isBold(beside) && cell.formula !== null && cell.formula.relative === beside.formula?.relative && name?.input.kind === "text" && isBold(name);
  };
  return [...Map.groupBy(put, ({ cell }) => cell.at.col).values()].flatMap((all) => {
    const totals = all.filter(isPlainTotal);
    const figures = all.filter(({ cell, beside }) => !isBold(cell) && !isBold(beside));
    return totals.length === 0 || figures.length < FIGURES || all.some(({ cell }) => isBold(cell)) ? [] : [totals];
  });
}

export function plainTotals({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  return [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) =>
    plainOn(was.model, old, now.model, sheet).flatMap((totals): Finding[] => {
      const [first] = totals;
      if (first === undefined) return [];
      const one = totals.length === 1;
      const beside = placesOf(totals.map((t) => t.beside.at), NAMED);
      return [
        {
          key: `plain totals ${sheet.name} ${columnLetters(first.cell.at.col)}`,
          at: cellsOn(sheet.name, totals.map((t) => t.cell.at), NAMED),
          seen: `${one ? "the new total is" : "the new totals are"} not bold, as ${one ? "the same one" : "the same ones"} beside ${one ? "it" : "them"} (${beside}) and ${one ? "the name of its row" : "the names of their rows"} are`,
          fix: `Set ${one ? "it" : "them"} bold`,
          rank: 3,
        },
      ];
    }),
  );
}
