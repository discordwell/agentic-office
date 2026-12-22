// The heading rows of a table whose reader could not say them, and a table that runs over a page's end as one: its
// rows on the next page after its rows on this one, a heading row the PDF repeats there left out.
import type { PageModel } from "../../core/pdf/read/index.ts";
import { FIGURE } from "../word-from-pdf/rows.ts";
import type { Span } from "../word-from-pdf/widths.ts";
import { cutInTwo } from "./cut.ts";
import { dayOf } from "./day.ts";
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

/** How many of two tables' first rows say the same, cell by cell. */
function alikeRows(a: RawTable, b: RawTable, face: FaceOf): number {
  const said = (t: RawTable, row: number): string => JSON.stringify(filledIn(t, row).sort((x, y) => x.col - y.col).map((c) => textOf(c.words, face).text));
  let k = 0;
  while (k < Math.min(MOST, a.rows, b.rows) && filledIn(a, k).length > 0 && said(a, k) === said(b, k)) k++;
  return k;
}

/** Whether a page's first row may be the rest of the row the page before ends with: it fills half the columns or fewer, and is no total's, a word with its figure. */
function restOfRow(table: RawTable, first: readonly RawCell[], face: FaceOf): boolean {
  const filled = Array.from({ length: table.rows - (table.head ?? 0) }, (_, k) => filledIn(table, k + (table.head ?? 0)).length).sort((a, b) => a - b);
  if (first.length === 0 || first.length > 0.5 * (filled[Math.floor(filled.length / 2)] ?? 0)) return false;
  const [label, ...others] = [...first].sort((a, b) => a.col - b.col).map((c) => textOf(c.words, face).text);
  return !(first.some((c) => c.col === 0) && /\p{L}/u.test(label ?? "") && others.some((o) => FIGURE.test(o)));
}

/** Whether a cell's words stop within a number, a date or a word that the next page's go on with. */
const cutWithin = (a: string, b: string): boolean =>
  cutInTwo(a, b) || (/[\p{L}\p{N}]-$/u.test(a) && /^[\p{Ll}\p{N}]/u.test(b)) || (dayOf(a) === null && dayOf(`${a} ${b}`) !== null);

/** Whether a cell's words stop within a sentence that the next page's go on with. */
const runsOn = (a: string, b: string): boolean => /[\p{L}\p{N},]$/u.test(a) && /\s/u.test(a) && /^\p{Ll}/u.test(b);

/** Whether a page's first row is the rest of the row the page before ends with, and whether that is sure: it has words for fewer of its cells, and they go on within a figure or, each of them, within a sentence. */
function restIn(table: RawTable, first: readonly RawCell[], face: FaceOf): Joint["rest"] {
  const above = new Map(filledIn(table, table.rows - 1).map((c) => [c.col, textOf(c.words, face).text] as const));
  const pairs = first.map((c) => [above.get(c.col) ?? "", textOf(c.words, face).text] as const);
  const under = first.length > 0 && first.length < above.size && first.every((c) => above.has(c.col));
  if (under && (pairs.some(([a, b]) => cutWithin(a, b)) || pairs.every(([a, b]) => runsOn(a, b)))) return "sure";
  return restOfRow(table, first, face) ? "maybe" : "none";
}

/** How the rows of a table go on in another's columns. */
export interface Joint {
  /** How many heading rows the table they go on from has. */
  readonly head: number;
  /** How many of its first rows are the other's heading rows, printed again. */
  readonly again: number;
  /** The column of the other that each of its own is. */
  readonly at: readonly number[];
  /** Whether its first row under those goes on with the other's last, which the page's end cuts. */
  readonly rest: "sure" | "maybe" | "none";
}

/** The rows that head both tables, printed again over the second; a first row of several cells said twice is one, whatever the readers made of it. */
function headsOfBoth(table: RawTable, next: RawTable, heads: readonly [number, number], face: FaceOf): number {
  const alike = alikeRows(table, next, face);
  const other = heads[0] === heads[1] && heads[0] > 0;
  return heads.find((h) => h > 0 && h <= alike) ?? (alike > 0 && !other && filledIn(table, 0).length > 1 ? 1 : 0);
}

/** How `next`, the first table of the page after `table`'s last, goes on in it; null where it is another: it has other heading rows, or its words stand in other columns. */
export function jointOf(table: RawTable, next: RawTable, pages: readonly PageModel[], face: FaceOf): Joint | null {
  const [here, there] = [table.part, next.part];
  if (here !== null && here.of === there?.of) {
    const at = Array.from({ length: next.cols }, (_, j) => j);
    return { head: headOf(here.of, pages, face), again: 0, at, rest: there.from < here.from + table.rows ? "sure" : "none" };
  }
  const heads = [headOf(table, pages, face), headOf(next, pages, face)] as const;
  const again = headsOfBoth(table, next, heads, face);
  if (again === 0 && heads[1] > 0) return null;
  const at = columnsIn(table, next) ?? (again > 0 && table.cols === next.cols ? Array.from({ length: next.cols }, (_, j) => j) : null);
  if (at === null) return null;
  const first = filledIn(next, again).map((c) => ({ ...c, col: at[c.col] ?? 0 }));
  return { head: again > 0 ? again : heads[0], again, at, rest: next.page > table.last ? restIn(table, first, face) : "none" };
}

/** `table` with the rows of `next`, the first of the page after its last, below its own; null where `next` is another table. */
export function goneOn(table: RawTable, next: RawTable, pages: readonly PageModel[], face: FaceOf): RawTable | null {
  const joint = jointOf(table, next, pages, face);
  if (joint === null) return null;
  const { head, again, at, rest } = joint;
  const sure = rest === "sure";
  const down = table.rows - again - (sure ? 1 : 0);
  const under = next.cells.flatMap((c): RawCell[] => {
    const to = at[c.col + c.cols - 1] ?? 0;
    const col = at[c.col] ?? 0;
    return c.row < again ? [] : [{ ...c, row: c.row + down, col, cols: to - col + 1 }];
  });
  const gone = new Map(under.flatMap((c) => (sure && c.row === table.rows - 1 ? [[c.col, c.words] as const] : [])));
  const cells = table.cells.map((c) => (c.row === table.rows - 1 && gone.has(c.col) ? { ...c, words: [...c.words, ...(gone.get(c.col) ?? [])] } : c));
  const start = Math.min(...under.filter((c) => c.row === table.rows && c.words.length > 0).map((c) => c.col));
  return {
    ...table,
    last: next.last,
    rows: down + next.rows,
    cells: [...cells, ...under.filter((c) => !sure || c.row >= table.rows)],
    head: head === 0 ? null : head,
    lines: new Set([...table.lines, ...next.lines]),
    across: table.across || next.across,
    doubts: [
      ...table.doubts,
      ...next.doubts.filter((d) => d.row >= again).map((d) => ({ ...d, row: d.row + down, col: at[d.col] ?? 0 })),
      ...(rest === "maybe" ? [{ row: table.rows, col: start, why: `the row may be the rest of the one above, cut by the end of page ${table.last}` }] : []),
    ],
  };
}
