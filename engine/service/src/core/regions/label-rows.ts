// Region detection, what tells a header row from a form's label rows. A form's rows hold a label beside its value,
// "Dated: | 3 May": the label ends in a colon, or it is bold beside a plain text as the label of the row next to it is,
// or what it labels is a year or a date among other values. Such a row heads no column. A row of headings whose cells
// are bold or filled, as the cells under them are not, is a table's header whether or not it heads numbers, as a form's
// empty table heads none yet. The rows under a header are its table's where their columns are typed alike, or most of
// them are: a list may hold a column of house names and numbers.
import type { CellModel } from "../sml/model.ts";
import { DETECTION, numbersBelow, rowsAfter, typingOf, type Cols, type Scope, type Span } from "./detect.ts";
import { isHeading, isTextHeading, textOf } from "./grid.ts";
import { allHeadings, apart } from "./grid-rows.ts";
import { typingKind } from "./typing.ts";
import { numberedRow } from "./numbered.ts";

const colon = (c: CellModel | undefined): boolean => textOf(c)?.endsWith(":") === true;

const isBold = (s: Scope, c: CellModel | undefined): boolean =>
  c !== undefined && s.grid.styles.classOf(c.xf)?.font.bold === true;

/** A bold text and one plain text beside it, and nothing else in the row. */
function boldLabel(s: Scope, row: number): boolean {
  const [label, value, more] = s.cells(row);
  const texts = textOf(label) !== null && value !== undefined && typingKind(value, s.grid.styles) === "text";
  return texts && more === undefined && isBold(s, label) && !isBold(s, value);
}

/**
 * One year or date beside a label that looks as the next row's does, "Season | 2031", over a rate and a count or
 * over other years: values of more than one number format, or years and dates throughout, are no column a year heads.
 */
function yearLabel(s: Scope, row: number): boolean {
  const here = s.cells(row);
  const values = (cells: readonly CellModel[]): CellModel[] =>
    cells.filter((c) => typingKind(c, s.grid.styles) !== "text");
  const [year, more] = values(here);
  const under = rowsAfter(s, row, DETECTION.lookahead).map((r) => s.cells(r));
  const label = here[0];
  if (year === undefined || more !== undefined || year === label || label?.xf !== under[0]?.[0]?.xf) return false;
  const below = values(under.flat().filter((c) => c.at.col === year.at.col));
  const formats = new Set(below.map((c) => s.grid.styles.classOf(c.xf)?.numberFormat.code));
  return formats.size > 1 || (below.length > 0 && below.every((c) => isHeading(c, s.grid.styles)));
}

/** Whether the row holds a label beside what it labels, not headings over columns. */
export function labelRow(s: Scope, row: number): boolean {
  const here = s.cells(row);
  const next = s.cells(rowsAfter(s, row, 1)[0] ?? 0);
  if (colon(here[0]) && !here.every(colon)) {
    const headed = new Set(here.slice(1).map((c) => c.at.col));
    const numbers = next.some((c) => headed.has(c.at.col) && typingKind(c, s.grid.styles) === "number");
    return colon(next[0]) || !numbers;
  }
  return yearLabel(s, row) || (boldLabel(s, row) && (boldLabel(s, row - 1) || boldLabel(s, row + 1)));
}

/** The rows a list has in a row before one more like them heads nothing, and so many where each holds a number or a date. */
const LIST_ROWS = 3;
const VALUED_ROWS = 2;

/** Whether the row is one more of a list: each of the rows right above it fills its columns, three or more, in its look. */
export function listRow(s: Scope, row: number): boolean {
  const line = (r: number): string => s.cells(r).map((c) => `${c.at.col} ${apart(s.grid.styles, c)}`).join(" | ");
  const here = line(row);
  if (s.cells(row).length < 3) return false;
  const like = (rows: number): number[] => Array.from({ length: rows }, (_, k) => row - 1 - k).filter((r) => line(r) === here);
  const valued = (r: number): boolean => s.cells(r).some((c) => ["number", "date"].includes(typingKind(c, s.grid.styles)));
  return like(LIST_ROWS).length === LIST_ROWS || like(VALUED_ROWS).filter(valued).length === VALUED_ROWS;
}

/** The row's `cells` are headings, each bold or filled, and those of the row right under it look otherwise. */
export function setApart(s: Scope, row: number, cells: readonly CellModel[]): boolean {
  if (!allHeadings(s.grid, cells, 2)) return false;
  const under = new Map(s.cells(row + 1).map((c) => [c.at.col, apart(s.grid.styles, c)] as const));
  const values = cells.slice(1).filter((c) => under.has(c.at.col));
  return (
    cells.every((c) => apart(s.grid.styles, c) !== "") &&
    values.length > 0 &&
    values.every((c) => under.get(c.at.col) !== apart(s.grid.styles, c))
  );
}

/** A header row set apart by its look over a row with none: that row is the table's first. */
const overPlain = (s: Scope, row: number): boolean =>
  setApart(s, row, s.cells(row)) && s.cells(row + 1).every((c) => apart(s.grid.styles, c) === "");

/**
 * The header rows from `row`: it, then each next row of headings that heads numbers, but none under one set apart. A
 * row of numbers that count up is the last: under words, "Week" over 1 to 8, with its corner empty.
 */
export function headerRows(s: Scope, row: number): Span {
  let last = row;
  const left = Math.min(...s.cells(row).map((c) => c.at.col));
  if (numberedRow(s, row, s.cells(row))) return { first: row, last };
  while (last - row + 1 < DETECTION.headerRows && !overPlain(s, last)) {
    const next = last + 1;
    const here = s.cells(next);
    const first = here[0];
    if (first !== undefined && textOf(first) === null && numberedRow(s, next, here)) return { first: row, last: next };
    if (first === undefined || !here.every((c) => isTextHeading(c, s.grid.styles))) break;
    if (here.length === 1 && first.at.col <= left) break;
    if (!numbersBelow(s, new Set(here.map((c) => c.at.col)), next)) break;
    last = next;
  }
  return { first: row, last };
}

/**
 * The rows' columns are each typed alike, or at least two of three are: three or more under any header, as a form of
 * labels beside values has as many columns of either, and two under a header row set apart by its look.
 */
export function typedAlike(s: Scope, header: Span | null, rows: readonly number[], cols: Cols): boolean {
  const { alike, mixed } = typingOf(s, rows, cols.left, cols.right);
  if (mixed === 0) return true;
  const within = (header === null ? [] : s.cells(header.last)).filter((c) => c.at.col >= cols.left && c.at.col <= cols.right);
  const least = header !== null && setApart(s, header.last, within) ? 2 : 3;
  return alike >= Math.max(least, 2 * mixed);
}
