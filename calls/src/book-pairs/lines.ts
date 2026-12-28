// The text of a workbook's changes, as ao's folder writes a line: a cell, a row, a column, a list that was sorted.
import { cellKey, linePlaces, lineText, sheetLinesOf, wordsOf } from "@agentic-office/service/ao/xlsx";
import { sortedBy } from "@agentic-office/service/core/book-pairs";
import type { CellModel, Habits, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1, quoteSheet, type Area } from "@agentic-office/types";
import { cellOf, commentsOn } from "../book/cells.ts";

export const addressOf = (s: SheetModel, cells: string): string => `${quoteSheet(s.name)}!${cells}`;
export const rowsText = (first: number, last: number): string => `${first}:${last}`;
export const colsText = (first: number, last: number): string => `${columnLetters(first)}:${columnLetters(last)}`;

export const cellLine = (m: WorkbookModel, c: CellModel): string => `${cellKey(c.at.row, c.at.col)}: ${lineText(c, m)}`.trimEnd();

/** The line that `read` shows a cell on. */
export const lineShowing = (m: WorkbookModel, s: SheetModel, row: number, col: number): string => addressOf(s, linePlaces(m, s).showing(row, col));

/** A row's line as `read` gives it; of a row that has none of its own, its cells' lines. */
export const rowLine = (m: WorkbookModel, s: SheetModel, row: number): string =>
  linePlaces(m, s).row(row)?.text ?? (s.cells.row(row).filter((c) => c.input.kind !== "empty" || c.cached !== null).map((c) => cellLine(m, c)).join(" · ") || `${row} |`);

/** A column's line: its cells as they are shown, those of the rows `but` left out. */
export function colLine(m: WorkbookModel, s: SheetModel, col: number, habits?: Habits, but: ReadonlySet<number> = new Set()): string {
  const comments = commentsOn(s);
  const cells = s.cells.rowNumbers().flatMap((r) => { const c = but.has(r) ? undefined : s.cells.get(r, col); return c === undefined || (c.input.kind === "empty" && c.cached === null) ? [] : [cellOf(m, s, r, col, comments, habits)]; });
  return `${colsText(col, col)}: ${cells.map((c) => c.shown || (c.formula ?? "")).join(" | ")}`.trimEnd();
}

/** A sheet's line without its number, which goes up and down with the others. */
export const sheetLine = (m: WorkbookModel, s: SheetModel): string => {
  const line = sheetLinesOf(m)[m.sheets.indexOf(s)];
  return line === undefined ? s.name : [s.name, ...wordsOf({ ...line, opens: false })].join(" · ");
};

/**
 * How rows stand, as the line of the folder that sorts them says it, or as they stand where no column orders them.
 * `past`: columns that say nothing of it.
 */
export function orderLine(s: SheetModel, first: number, last: number, past?: ReadonlySet<number>): string {
  const by = sortedBy(s, first, last, past);
  if (by !== null) return `sort rows ${first} to ${last} by ${columnLetters(by.col)}${by.descending ? " descending" : ""}`;
  return `rows ${first} to ${last} in no order of a column`;
}

/** The same of a block of columns, whose rows went by themselves while other cells beside them stood still. */
export function blockOrder(s: SheetModel, { top, bottom, left, right }: Area): string {
  const others = Array.from({ length: s.used?.right ?? 0 }, (_, k) => k + 1).filter((c) => c < left || c > right);
  const by = sortedBy(s, top, bottom, new Set(others));
  const cells = formatA1({ top, bottom, left, right }, null);
  return by === null ? `${cells} in no order of a column` : `sort ${cells} by ${columnLetters(by.col)}${by.descending ? " descending" : ""}`;
}
