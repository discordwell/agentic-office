// A tagged table's cells in their columns. A row that names all its cells has each in the first free column, as the
// tags are read. A PDF's maker may leave the cells of no words out of the tags, so the rest of such a row would stand a
// column too far left: its cells go where their words stand under the full rows' columns.
import type { Span } from "../word-from-pdf/widths.ts";
import type { PrintedWord, RawCell, RawTable } from "./raw.ts";

export interface Slot {
  readonly element: number;
  readonly rows: number;
  readonly cols: number;
  readonly heads: boolean;
}

type Filled = Pick<Slot, "rows" | "cols"> & { readonly words: readonly PrintedWord[] };

const spanOf = (words: readonly PrintedWord[]): Span => ({ x0: Math.min(...words.map((w) => w.x0)), x1: Math.max(...words.map((w) => w.x1)) });

/** How far words stand from a column's: 0 where they share a place, and how far their middles are apart. */
function off(words: Span, column: Span): readonly [number, number] {
  const gap = Math.max(0, column.x0 - words.x1, words.x0 - column.x1);
  return [gap, Math.abs(column.x0 + column.x1 - words.x0 - words.x1) / 2];
}

export function placedCells(rows: readonly (readonly Filled[])[]): Pick<RawTable, "cells" | "doubts"> {
  const taken = new Set<string>();
  const cells: RawCell[] = [];
  const doubts: { row: number; col: number; why: string }[] = [];
  const firstFree = (row: number, from: number): number => {
    let col = from;
    while (taken.has(`${row} ${col}`)) col++;
    return col;
  };
  const put = (row: number, col: number, c: Filled): void => {
    const down = Math.min(c.rows, rows.length - row);
    for (let a = 0; a < down; a++) for (let b = 0; b < c.cols; b++) taken.add(`${row + a} ${col + b}`);
    cells.push({ row, col, rows: down, cols: c.cols, words: c.words });
  };
  // How wide each row is as the tags are read; the widest are whole.
  const inTurn = (row: number): number[] => {
    let col = 0;
    return (rows[row] ?? []).map((c) => {
      const at = firstFree(row, col);
      col = at + c.cols;
      return at;
    });
  };
  const widthOf = (row: number, at: readonly number[]): number => {
    const own = Math.max(0, ...at.map((col, k) => col + (rows[row]?.[k]?.cols ?? 1)));
    return firstFree(row, own);
  };
  const whole = rows.map((_, row) => {
    const at = inTurn(row);
    rows[row]?.forEach((c, k) => put(row, at[k] ?? 0, c));
    return widthOf(row, at);
  });
  const cols = Math.max(0, ...whole);
  if (whole.every((w) => w === cols)) return { cells, doubts };
  const columns = Array.from({ length: cols }, (_, j): Span => spanOf(cells.flatMap((c) => (whole[c.row] === cols && c.col === j && c.cols === 1 ? c.words : []))));
  cells.length = 0;
  taken.clear();
  rows.forEach((row, r) => {
    const at = inTurn(r);
    if (widthOf(r, at) === cols) {
      row.forEach((c, k) => put(r, at[k] ?? 0, c));
      return;
    }
    let next = 0;
    row.forEach((c, k) => {
      if (c.words.length === 0) return;
      const after = row.slice(k + 1).reduce((n, x) => n + x.cols, 0);
      const free = Array.from({ length: Math.max(1, cols - after - c.cols - next + 1) }, (_, j) => next + j).filter((j) => !taken.has(`${r} ${j}`));
      const under = (j: number): readonly [number, number] => {
        const over = columns.slice(j, j + c.cols).filter((s) => Number.isFinite(s.x0));
        return over.length === 0 ? [Infinity, Infinity] : off(spanOf(c.words), { x0: Math.min(...over.map((s) => s.x0)), x1: Math.max(...over.map((s) => s.x1)) });
      };
      const [best, second] = free.map((j) => ({ j, d: under(j) })).sort((a, b) => a.d[0] - b.d[0] || a.d[1] - b.d[1]);
      const col = best?.j ?? firstFree(r, next);
      if (best === undefined || best.d[0] > 0 || (second !== undefined && second.d[0] === 0 && second.d[1] < 2 * best.d[1]))
        doubts.push({ row: r, col, why: "the PDF leaves out the empty cells of its row, and its words stand between two columns" });
      put(r, col, c);
      next = col + c.cols;
    });
  });
  return { cells, doubts };
}
