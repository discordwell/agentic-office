// The cells of a list beside a table that went with a row deleted for the table's sake: a row line holds both, so the
// receipt names them, as nothing else of the save says that the list lost a row.
import { isFilled, shownText } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters } from "@agentic-office/types";
import { blockOf, blocksOf } from "./blocks.ts";
import type { SheetEdit } from "./edits.ts";
import type { SideList } from "../../core/regions/index.ts";

/** Rows named one by one; past this many the rest are counted. */
const NAMED = 4;

const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;
const cellsOf = (s: SheetModel, row: number, l: SideList): CellModel[] =>
  s.cells.row(row).filter((c) => isFilled(c) && l.left <= c.at.col && c.at.col <= l.right);

/** Whether the list still holds the row's first word, on a line the save wrote for it elsewhere. */
function stays(now: { readonly book: WorkbookModel; readonly sheet: SheetModel | undefined }, l: SideList, word: string): boolean {
  const { book, sheet } = now;
  if (sheet === undefined) return false;
  return sheet.cells.rowNumbers().some((r) => cellsOf(sheet, r, l).some((c) => shownText(c, book).shown === word));
}

/**
 * "Boats row 3 took F3 "Weeks at most" and G3 "20" with it, of the list beside the table: …", for each row of a table
 * that a save deleted; `named` gives a sheet's name in the saved book `after`.
 */
export function goneBeside(
  before: WorkbookModel,
  after: WorkbookModel,
  edits: readonly SheetEdit[],
  named: (sheet: string) => string,
): string[] {
  const out: string[] = [];
  for (const e of edits) {
    if (e.kind !== "delete" || e.axis !== "rows") continue;
    const sheet = before.sheets.find((s) => s.name === e.sheet);
    if (sheet === undefined) continue;
    const blocks = blocksOf(sheet, before);
    const now = { book: after, sheet: after.sheets.find((s) => s.name === named(e.sheet)) };
    for (let row = e.first; row <= e.last; row++) {
      const lists = blockOf(blocks, row)?.lists ?? [];
      const table = lists.toSorted((a, b) => b.right - b.left - (a.right - a.left))[0];
      if (table === undefined || cellsOf(sheet, row, table).length === 0) continue;
      const gone = lists
        .filter((l) => l !== table)
        .flatMap((l) => {
          const cells = cellsOf(sheet, row, l);
          const [first] = cells;
          return first === undefined || stays(now, l, shownText(first, before).shown) ? [] : cells;
        })
        .map((c) => `${columnLetters(c.at.col)}${row} "${shownText(c, before).shown}"`);
      if (gone.length > 0)
        out.push(
          `${named(e.sheet)} row ${row} took ${listed(gone)} with it, of the list beside the table: write them again in that list if they are to stay`,
        );
    }
  }
  const more = out.length - NAMED;
  return more <= 0
    ? out
    : [...out.slice(0, NAMED), `${more} more ${more === 1 ? "row" : "rows"} took cells of the list beside the table along`];
}
