// A table of a PDF's pages as its cells stand, before their words are read as values: each cell's place, how many rows
// and columns it takes, and the words drawn in it. Three readers make one: tagged.ts from the cells the file itself
// names, boxed.ts from the rules drawn round them, columned.ts from where the words stand.
import type { TextLine } from "../../core/pdf/read/index.ts";
import type { Word } from "../word-from-pdf/rows.ts";

export interface PrintedWord extends Word {
  /** From 1. */
  readonly page: number;
}

export interface RawCell {
  /** From 0. */
  readonly row: number;
  readonly col: number;
  readonly rows: number;
  readonly cols: number;
  readonly words: readonly PrintedWord[];
}

export interface RawTable {
  /** The pages it starts and ends on, from 1. */
  readonly page: number;
  readonly last: number;
  readonly rows: number;
  readonly cols: number;
  readonly cells: readonly RawCell[];
  /** How many of its first rows head its columns, where its reader can say; null where its look must. */
  readonly head: number | null;
  /** The words the file names as its caption; "" for none. */
  readonly caption: string;
  /** The lines of the pages it is read from. */
  readonly lines: ReadonlySet<TextLine>;
  /** Cells its reader placed without being sure, by row and column. */
  readonly doubts: readonly { readonly row: number; readonly col: number; readonly why: string }[];
  /** The words of a row under its heading run over its columns. */
  readonly across: boolean;
  /** Rules drawn on the page part its columns, as its reader saw. */
  readonly ruled: boolean;
  /** The table it is one page's rows of, and its first row there; null for a table read by itself. */
  readonly part: { readonly of: RawTable; readonly from: number } | null;
}

/** The table without the rows and columns no word stands in; the rows of `kept` stay. */
export function withoutBlanks<T extends RawTable>(t: T): T {
  const filled = t.cells.filter((c) => c.words.length > 0);
  const rowsHeld = new Set(filled.flatMap((c) => Array.from({ length: c.rows }, (_, k) => c.row + k)));
  const colsHeld = new Set(filled.flatMap((c) => Array.from({ length: c.cols }, (_, k) => c.col + k)));
  if (rowsHeld.size === t.rows && colsHeld.size === t.cols) return t;
  const at = (held: ReadonlySet<number>, k: number): number => [...held].filter((h) => h < k).length;
  const span = (held: ReadonlySet<number>, from: number, n: number): number =>
    Array.from({ length: n }, (_, k) => from + k).filter((k) => held.has(k)).length;
  return {
    ...t,
    rows: rowsHeld.size,
    cols: colsHeld.size,
    head: t.head === null ? null : span(rowsHeld, 0, t.head),
    cells: t.cells.flatMap((c) => {
      const [rows, cols] = [span(rowsHeld, c.row, c.rows), span(colsHeld, c.col, c.cols)];
      return rows === 0 || cols === 0 ? [] : [{ ...c, row: at(rowsHeld, c.row), col: at(colsHeld, c.col), rows, cols }];
    }),
    doubts: t.doubts.map((d) => ({ ...d, row: at(rowsHeld, d.row), col: at(colsHeld, d.col) })),
  };
}

/** Whether cells are a table's: words in two rows and two columns or more. */
export const isTable = (cells: readonly RawCell[]): boolean => {
  const filled = cells.filter((c) => c.words.length > 0);
  return new Set(filled.map((c) => c.row)).size > 1 && new Set(filled.map((c) => c.col)).size > 1;
};
