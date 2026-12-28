// The text of a workbook's changes, as ao's folder writes a line: a cell, a row, a column, a list that was sorted.
import { cellKey, cellText, lineText, sheetLinesOf, wordsOf } from "@agentic-office/service/ao/xlsx";
import { sortedBy } from "@agentic-office/service/core/book-pairs";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, quoteSheet } from "@agentic-office/types";

export const addressOf = (s: SheetModel, cells: string): string => `${quoteSheet(s.name)}!${cells}`;
export const rowsText = (first: number, last: number): string => `${first}:${last}`;
export const colsText = (first: number, last: number): string => `${columnLetters(first)}:${columnLetters(last)}`;

export const cellLine = (m: WorkbookModel, c: CellModel): string => `${cellKey(c.at.row, c.at.col)}: ${lineText(c, m)}`.trimEnd();

/** The cells of a row or a column behind its number or letter; a formula by what it comes to. */
export function cellsLine(m: WorkbookModel, name: string, cells: readonly CellModel[], place: (c: CellModel) => number): string {
  const texts: string[] = [];
  for (const c of cells) {
    const text = c.input.kind === "formula" ? cellText(c, m) : lineText(c, m);
    const at = Math.max(0, place(c));
    while (texts.length < at) texts.push("");
    texts[at] = (c.input.kind === "formula" ? text.slice(text.lastIndexOf(" → ") + 1) : text).replaceAll("|", "\\|");
  }
  while (texts.at(-1) === "") texts.pop();
  return `${name} |${texts.map((t) => ` ${t}`).join(" |")}`;
}

export const rowLine = (m: WorkbookModel, s: SheetModel, row: number): string => cellsLine(m, String(row), s.cells.row(row), (c) => c.at.col - (s.used?.left ?? 1));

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
