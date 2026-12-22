// Words of a look line of format.md that are of whole rows or columns and no look of cells: `A4:H4: height 30`,
// `B2:B9: width 20`, `C:C: hidden`. Each sets the rows or the columns of its line's range.
import { columnLetters, MAX_COLS, MAX_ROWS, parseA1, type Area } from "@agentic-office/types";
import type { From, SheetEdit } from "./edits.ts";
import { hiddenEdit } from "./hidden-lines.ts";
import { heightEdit, heightTyped } from "./height-line.ts";

const HEIGHT = /^(?:row )?heights?:? (fit|\d+(?:\.\d+)?(?: ?pt)?)$/iu;
const WIDTH = /^(?:col(?:umn)? )?widths?:? (fit|\d+(?:\.\d+)?)$/iu;
const HIDDEN = /^(?:(hidden|hide)|unhidden|unhide|not hidden|shown)$/iu;

export const isLineWord = (word: string): boolean => [HEIGHT, WIDTH, HIDDEN].some((r) => r.test(word));

const wholeRows = (a: Area): boolean => a.left === 1 && a.right === MAX_COLS;
const wholeCols = (a: Area): boolean => a.top === 1 && a.bottom === MAX_ROWS;

/** What such a word asks of the lines of `range`: its edit, or why it asks for none. */
export function lineWordEdit(sheet: string, range: string, word: string, from: Omit<From, "after">): SheetEdit | string {
  const p = parseA1(range);
  if (!p.ok) return `${range} is no range`;
  const a = p.range;
  const rows = { first: a.top, last: a.bottom };
  const height = HEIGHT.exec(word)?.[1];
  if (height !== undefined) {
    if (wholeCols(a)) return `a height is of rows: name them, as \`4:9: ${word}\``;
    const h = heightTyped(`1 ${height}`)?.height;
    return h === undefined ? "a row's height is from 1 to 409 points" : heightEdit(sheet, rows, h, from);
  }
  const width = WIDTH.exec(word)?.[1]?.toLowerCase();
  if (width !== undefined) {
    if (wholeRows(a)) return `a width is of columns: name them, as \`B:D: ${word}\``;
    const [l, r] = [columnLetters(a.left), columnLetters(a.right)];
    const fit = width === "fit";
    const target = { range: fit ? `${l}:${r}` : `${l}1:${r}1`, width: fit ? ("fit" as const) : Number(width) };
    return { kind: "look", sheet, target, from: { ...from, after: `${l === r ? l : `${l}:${r}`} ${width}` } };
  }
  const hidden = HIDDEN.exec(word)?.[1] !== undefined;
  if (wholeRows(a)) return hiddenEdit(sheet, "rows", [rows], hidden, from);
  if (wholeCols(a)) return hiddenEdit(sheet, "cols", [{ first: a.left, last: a.right }], hidden, from);
  return `whole rows or columns are hidden, not cells: \`${rows.first}:${rows.last}: hidden\` or \`${columnLetters(a.left)}:${columnLetters(a.right)}: hidden\``;
}
