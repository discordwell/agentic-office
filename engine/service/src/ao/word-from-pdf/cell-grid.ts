// A table whose cells are read already (ao/book-from-pdf/raw.ts) as the Word file draws it, and one that goes on from
// the page before as one with it.
import type { PageModel, TextSpan } from "../../core/pdf/read/index.ts";
import { textOf } from "../book-from-pdf/look.ts";
import { goneOn as cellsOver, headOf, jointOf } from "../book-from-pdf/over.ts";
import type { RawTable } from "../book-from-pdf/raw.ts";
import { goneOn, gridIn, repeatsHead, type Grid } from "./grid-look.ts";
import { rowsOfWords, ruledColumns } from "./grid.ts";
import type { Word } from "./rows.ts";
import { goingOn } from "./text.ts";
import type { Face, TableCell } from "./types.ts";
import { placesOf } from "./widths.ts";

/** The grid of a table on one page, its cells' words marked bold or italic against `own`, the body text's face. */
export function gridFrom(table: RawTable, pages: readonly PageModel[], own: Face, face: (s: TextSpan) => Face): Grid | null {
  const page = pages[table.page - 1];
  if (page === undefined) return null;
  const rows = Array.from({ length: table.rows }, (_, k) => table.cells.filter((c) => c.row === k && c.words.length > 0));
  const at = new Map<Word, number>(table.cells.flatMap((c) => c.words.map((w) => [w, c.col] as const)));
  const wide = new Map<Word, number>(table.cells.flatMap((c) => (c.cols > 1 ? c.words.map((w) => [w, c.cols] as const) : [])));
  const groups = rows.map((cells) => rowsOfWords(cells.flatMap((c) => c.words)));
  const columns = placesOf(Array.from({ length: table.cols }, (_, j) => [...at].flatMap(([w, col]) => (col === j && !wide.has(w) ? [w] : []))));
  const alone = groups.flat().map((r) => ({ ...r, words: r.words.filter((w) => !wide.has(w)) }));
  const rooms = ruledColumns(alone.filter((r) => r.words.length > 0), page.strokes);
  const ruled = rooms?.length === table.cols;
  const rules = ruled || rooms === null ? [] : [...rooms.map((r) => r.x0), rooms.at(-1)?.x1 ?? 0];
  const grid = gridIn({ groups, columns: ruled ? rooms : columns, ruled, rules, at, wide }, page, own, face);
  return { ...grid, look: { ...grid.look, header: grid.look.header || headOf(table, pages, face) > 0 }, cells: table };
}

/** What is not sure of a table's cells: its page, the row from 1, and why; a word its cell cuts in two among them. */
export interface Unsure {
  readonly page: number;
  readonly row: number;
  readonly why: string;
}

export function unsureOf(table: RawTable, face: (s: TextSpan) => Face): Unsure[] {
  const cut = table.cells.flatMap((c) => {
    const said = textOf(c.words, face);
    return said.cut ? [{ row: c.row, why: `"${said.text}" may end in one word that its cell was too narrow for` }] : [];
  });
  return [...table.doubts, ...cut].sort((a, b) => a.row - b.row).map(({ row, why }) => ({ page: table.page, row: row + 1, why }));
}

/** A table with the rows it has on the page after, and the heading rows printed again there, which are left out. */
export interface Joined {
  readonly grid: Grid;
  readonly again: readonly (readonly TableCell[])[];
}

/** `table` and `next`, which starts the page after it, as one; null where `next` is another table. */
export function joinedOn(table: Grid, next: Grid, pages: readonly PageModel[], face: (s: TextSpan) => Face): Joined | null {
  const [cells, more] = [table.cells, next.cells];
  if (cells === null || more === null) {
    const grid = goneOn(table, next);
    return grid === null ? null : { grid, again: next.look.rows.slice(0, repeatsHead(table, next) ? 1 : 0) };
  }
  const [joint, whole] = [jointOf(cells, more, pages, face), cellsOver(cells, more, pages, face)];
  if (joint === null || whole === null) return null;
  const { again, at, rest } = joint;
  const none: TableCell = { text: [], fill: null, align: "left" };
  const under = next.look.rows.slice(again).map((r) => table.columns.map((_, j) => r[at.indexOf(j)] ?? none));
  const cut = rest === "sure" ? under.shift() : undefined;
  const above = table.look.rows.map((r, k) => (cut === undefined || k < table.look.rows.length - 1 ? r : r.map((c, j) => ({ ...c, text: goingOn(c.text, cut[j]?.text ?? []) }))));
  const look = { ...table.look, header: table.look.header || joint.head > 0 };
  return { grid: { ...table, look: { ...look, rows: [...above, ...under] }, cells: whole }, again: next.look.rows.slice(0, again) };
}
