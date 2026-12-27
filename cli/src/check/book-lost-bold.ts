// A label that was bold and is plain since a script wrote it anew one row further down, or with more words: a value
// written by openpyxl takes the look of the cell it is put into, and the bold stays where the words stood. Said where most
// of the sheet's other bold words are bold still, of words that moved or were added to; bold taken off words that stand as
// they stood is somebody's wish.
import { colsNow, cut, rowsNow, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { cellsOn, placesOf } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

interface Label {
  readonly cell: CellModel;
  readonly words: string;
}
const labelsOf = (s: SheetModel): Label[] =>
  s.cells.rowNumbers().flatMap((r) => s.cells.row(r).flatMap((cell) => (cell.formula === null && cell.input.kind === "text" && /\p{L}/u.test(cell.input.s) ? [{ cell, words: cell.input.s.trim() }] : [])));
const isBold = (m: WorkbookModel, c: CellModel): boolean => m.styles.classOf(c.xf)?.font.bold === true;
/** Labels beside a label from which on its row is a table's heading. */
const HEADS = 2;
const only = <T>(xs: readonly T[] | undefined): T | undefined => (xs?.length === 1 ? xs[0] : undefined);

/** The bold labels of a sheet that say one thing alone in their column, each with the cell that says it now. */
function kept(was: WorkbookModel, old: SheetModel, sheet: SheetModel): (readonly [Label, Label])[] {
  const cols = colsNow(old, sheet, rowsNow(old, sheet)).now;
  const [before, after] = [Map.groupBy(labelsOf(old), (l) => l.cell.at.col), Map.groupBy(labelsOf(sheet), (l) => l.cell.at.col)];
  const [oldRows, rows] = [before, after].map((labels) => Map.groupBy([...labels.values()].flat(), (l) => l.cell.at.row));
  const wordsBeside = (labels: ReadonlyMap<number, readonly Label[]> | undefined, l: Label): Set<string> =>
    new Set((labels?.get(l.cell.at.row) ?? []).filter((x) => x !== l).map((x) => x.words));
  // A heading's word that a row further down says is that row's own: "Delivery" over a column, and as a cost.
  const isOther = (l: Label, at: Label): boolean => {
    const [had, has] = [wordsBeside(oldRows, l), wordsBeside(rows, at)];
    return had.size >= HEADS && ![...had].some((w) => has.has(w));
  };
  // The heading of a part, alone in its row, that is one of the rows with a figure now.
  const besides = (s: SheetModel, { cell }: Label): CellModel[] => s.cells.row(cell.at.row).filter((c) => c !== cell && isFilled(c));
  const isRowNow = (l: Label, at: Label): boolean => besides(old, l).length === 0 && besides(sheet, at).some((c) => c.input.kind === "number" || c.formula !== null);
  return [...before].flatMap(([col, all]) => {
    const now = after.get(cols.get(col) ?? 0) ?? [];
    const [had, has] = [all, now].map((labels) => Map.groupBy(labels, (l) => l.words));
    return all.flatMap((l) => {
      if (had?.get(l.words)?.length !== 1 || !isBold(was, l.cell)) return [];
      const same = has?.get(l.words) ?? [];
      const at = same.length > 0 ? only(same) : only(now.filter((x) => x.words.startsWith(l.words) && !/^[\p{L}\p{N}]/u.test(x.words.slice(l.words.length))));
      return at === undefined || isOther(l, at) || isRowNow(l, at) ? [] : [[l, at] as const];
    });
  });
}

export function lostBold({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  return [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]): Finding[] => {
    const all = kept(was.model, old, sheet);
    const plain = all.filter(([, at]) => !isBold(now.model, at.cell));
    const off = plain.filter(([l, at]) => l.words !== at.words || l.cell.at.row !== at.cell.at.row);
    const [first] = off;
    if (first === undefined || plain.length * 2 >= all.length) return [];
    const [had, at] = first;
    const more = off.length - 1;
    return [
      {
        key: `lost bold ${sheet.name}`,
        at: cellsOn(sheet.name, off.map(([, x]) => x.cell.at)),
        seen: `"${cut(at.words)}" was bold in ${placesOf([had.cell.at])} and is plain now${more === 0 ? "" : `, and so ${more === 1 ? "is 1 more" : `are ${more} more`}`}, while the sheet's other bold words are bold still`,
        fix: `Set ${more === 0 ? "it" : "them"} bold (openpyxl: the look goes with the cell, not with the value)`,
        rank: 3,
      },
    ];
  });
}
