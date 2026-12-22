// The heading rows of a table whose reader could not say them, and a table that runs over a page's end as one: its
// rows on the next page after its rows on this one, a heading row the PDF repeats there left out.
import type { PageModel } from "../../core/pdf/read/index.ts";
import { FIGURE } from "../word-from-pdf/rows.ts";
import type { Span } from "../word-from-pdf/widths.ts";
import { beforeSection, headsOverFigures } from "./kinds.ts";
import { isBold, shadeAt, textOf, type FaceOf } from "./look.ts";
import type { RawCell, RawTable } from "./raw.ts";

/** Most heading rows a table is taken to have. */
const MOST = 4;

const filledIn = (t: RawTable, row: number): RawCell[] => t.cells.filter((c) => c.row === row && c.words.length > 0);

/** The first rows for which `own` holds, with the rows their cells reach down to; 0 where every row's does. */
function leading(t: RawTable, own: (cells: readonly RawCell[]) => boolean): number {
  let k = 0;
  while (k < t.rows && k <= MOST && own(filledIn(t, k))) k++;
  const reach = Math.max(k, ...t.cells.filter((c) => c.row < k && c.words.length > 0).map((c) => c.row + c.rows));
  return reach > MOST || reach >= t.rows ? 0 : reach;
}

/** How many first rows head the columns: those its reader named, those in bold or on a shade no later row has, or words over figures. */
export function headOf(t: RawTable, pages: readonly PageModel[], face: FaceOf): number {
  if (t.head !== null) return t.head;
  const bold = leading(t, (cells) => cells.length > 0 && cells.every((c) => isBold(c.words, face)));
  const texts = Array.from({ length: t.rows }, (_, k) => filledIn(t, k).map((c) => textOf(c.words, face).text));
  const first = (k: number): boolean => filledIn(t, k)[0]?.col === 0;
  if (bold > 0) return beforeSection(texts, bold, first);
  const shade = (cells: readonly RawCell[]): string | null => {
    const w = cells[0]?.words[0];
    const page = pages[(w?.page ?? 0) - 1];
    return w === undefined || page === undefined ? null : shadeAt(page, w.x0 + 1, w.line.base - 0.3 * w.size);
  };
  const top = shade(filledIn(t, 0));
  const shaded = top === null ? 0 : leading(t, (cells) => shade(cells) === top);
  const later = Array.from({ length: t.rows - shaded }, (_, k) => shade(filledIn(t, shaded + k)));
  if (shaded > 0 && !later.includes(top)) return shaded;
  return headsOverFigures(texts, first);
}

/** Where each column's words stand; null for a column of merged cells alone. */
export function standing(t: RawTable): (Span | null)[] {
  return Array.from({ length: t.cols }, (_, j) => {
    const ws = t.cells.flatMap((c) => (c.col === j && c.cols === 1 ? c.words : []));
    return ws.length === 0 ? null : { x0: Math.min(...ws.map((w) => w.x0)), x1: Math.max(...ws.map((w) => w.x1)) };
  });
}

/** Each column of `next` as the column of `table` its words stand in; null where two stand in one, or one in none. */
function columnsIn(table: RawTable, next: RawTable): number[] | null {
  const [a, b] = [standing(table), standing(next)];
  const at = b.map((s, j) => {
    if (s === null) return table.cols === next.cols ? j : -1;
    const shared = a.map((o) => (o === null ? -Infinity : Math.min(o.x1, s.x1) - Math.max(o.x0, s.x0)));
    const best = shared.indexOf(Math.max(...shared));
    return (shared[best] ?? -1) > 0 ? best : -1;
  });
  return at.every((k, j) => k >= 0 && (j === 0 || k > (at[j - 1] ?? -1))) ? at : null;
}

const rowsText = (t: RawTable, rows: number, face: FaceOf): string =>
  t.cells
    .filter((c) => c.row < rows)
    .sort((x, y) => x.row - y.row || x.col - y.col)
    .map((c) => textOf(c.words, face).text)
    .filter((s) => s !== "")
    .join(" ");

/** Whether a page's first row may be the rest of the row the page before ends with: it fills half the columns or fewer, and is no total's, a word with its figure. */
function restOfRow(table: RawTable, first: readonly RawCell[], face: FaceOf): boolean {
  const filled = Array.from({ length: table.rows - (table.head ?? 0) }, (_, k) => filledIn(table, k + (table.head ?? 0)).length).sort((a, b) => a - b);
  if (first.length === 0 || first.length > 0.5 * (filled[Math.floor(filled.length / 2)] ?? 0)) return false;
  const [label, ...others] = [...first].sort((a, b) => a.col - b.col).map((c) => textOf(c.words, face).text);
  return !(first.some((c) => c.col === 0) && /\p{L}/u.test(label ?? "") && others.some((o) => FIGURE.test(o)));
}

/**
 * `table` with the rows of `next`, the first of the page after its last, below its own; null where `next` is another
 * table: it has other heading rows, or its words stand in other columns.
 */
export function goneOn(table: RawTable, next: RawTable, pages: readonly PageModel[], face: FaceOf): RawTable | null {
  const [head, again] = [headOf(table, pages, face), headOf(next, pages, face)];
  const same = head > 0 && again > 0 && rowsText(table, head, face) === rowsText(next, again, face);
  if (again > 0 && !same) return null;
  const at = columnsIn(table, next) ?? (same && table.cols === next.cols ? Array.from({ length: next.cols }, (_, j) => j) : null);
  if (at === null) return null;
  const down = table.rows - again;
  const cells = next.cells.flatMap((c): RawCell[] => {
    const to = at[c.col + c.cols - 1] ?? 0;
    const col = at[c.col] ?? 0;
    return c.row < again ? [] : [{ ...c, row: c.row + down, col, cols: to - col + 1 }];
  });
  const at0 = cells.filter((c) => c.row === table.rows && c.words.length > 0);
  const start = Math.min(...at0.map((c) => c.col));
  const cut = next.page > table.last && restOfRow(table, at0, face);
  return {
    ...table,
    last: next.last,
    rows: table.rows + next.rows - again,
    cells: [...table.cells, ...cells],
    head: head === 0 ? null : head,
    lines: new Set([...table.lines, ...next.lines]),
    doubts: [
      ...table.doubts,
      ...next.doubts.filter((d) => d.row >= again).map((d) => ({ ...d, row: d.row + down, col: at[d.col] ?? 0 })),
      ...(cut ? [{ row: table.rows, col: start, why: `the row may be the rest of the one above, cut by the end of page ${table.last}` }] : []),
    ],
  };
}
