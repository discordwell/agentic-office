// The box Excel draws a cell's note in, as its shape's x:Anchor: eight numbers, a column, a row (both from 0) and the
// pixels past each, for the box's top left corner and its bottom right one. Excel does not grow a note's box to its
// words, so a box of its usual size, two columns by about four rows, cuts a long note off: it is made as tall as the
// words need, and wider where they are many or the columns narrow.
import { columnPoints } from "../printing/index.ts";
import type { SheetModel } from "../sml/index.ts";

const PX_PER_PT = 96 / 72;
/** Excel on Windows' Calibri 11 digit: the narrower columns, so the box is never too small. */
const DIGIT_PX = 7;
const ROW_PT = 15;
/** Tahoma 9, Excel's font of a note, on average over English words, and its lines' step. */
const CHAR_PX = 6;
const LINE_PX = 15;
/** The box's own margins, both sides together. */
const PAD_PX = 12;
/** Two columns of the usual width, the least a box is wide; past LONG characters it is easier read wider. */
const LEAST_PX = 128;
const LONG = 120;
const WIDE_PX = 240;
/** Words break at spaces, so a line holds a little less than its characters would fill. */
const FULL = 0.88;

export interface NoteBox {
  readonly anchor: readonly number[];
  readonly widthPt: number;
  readonly heightPt: number;
}

function linesOf(text: string, width: number): number {
  const chars = Math.max(8, ((width - PAD_PX) / CHAR_PX) * FULL);
  return text.split("\n").reduce((n, l) => n + Math.max(1, Math.ceil(l.length / chars)), 0);
}

/** From `at` past the start of line `first`, the line and the pixels past its start `px` further on. */
function onward(size: (i: number) => number, first: number, at: number, px: number): [number, number] {
  let [i, left] = [first, at + px];
  while (left > size(i)) left -= size(i++);
  return [i, Math.round(left)];
}

const downIn = (sheet: SheetModel) => (r: number): number => {
  const x = sheet.rows.get(r + 1);
  return x?.hidden === true ? 0 : (x?.size ?? ROW_PT) * PX_PER_PT;
};
/** The height a note's words need in a box so wide, in pixels. */
export const heightOf = (text: string, width: number): number => linesOf(text, width) * LINE_PX + PAD_PX;
/** The row, from 0, and the pixels past its start `px` further down. */
export const furtherDown = (sheet: SheetModel, row: number, at: number, px: number): [number, number] => onward(downIn(sheet), row, at, px);

/** The box of a note of `text` on the cell of row `row` and column `col`, both from 1. */
export function noteBox(sheet: SheetModel, row: number, col: number, text: string): NoteBox {
  const across = (c: number): number => columnPoints(sheet, c + 1, DIGIT_PX) * PX_PER_PT;
  const down = downIn(sheet);
  const top = Math.max(row - 2, 0);
  const usual = {
    width: across(col) + across(col + 1),
    height: Array.from({ length: row + 2 - top }, (_, k) => down(top + k)).reduce((a, b) => a + b, 0) - 6,
  };
  const width = Math.max(usual.width, text.length > LONG ? WIDE_PX : LEAST_PX);
  const height = Math.max(usual.height, heightOf(text, width));
  const [right, x] = width === usual.width ? [col + 2, 15] : onward(across, col, 15, width);
  const [bottom, y] = height === usual.height ? [row + 2, 4] : onward(down, top, 10, height);
  return {
    anchor: [col, 15, top, 10, right, x, bottom, y],
    widthPt: Math.round(width / PX_PER_PT),
    heightPt: Math.round(height / PX_PER_PT),
  };
}
