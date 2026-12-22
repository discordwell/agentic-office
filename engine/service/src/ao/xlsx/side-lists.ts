// Lists that stand side by side in one block's rows, as a block of settings past an empty column beside a table. A row
// line holds its whole sheet row, so a row put in, deleted or sorted moves the cells of each, and the longer list's
// rows go on under the shorter one's last.
import { isFilled } from "../../core/regions/grid.ts";
import { TOTAL_LABEL } from "../../core/regions/scan.ts";
import { shownText } from "../../core/regions/shown.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters, type Area } from "@agentic-office/types";

/** The rows and columns of a region or a block, and its data rows. */
export interface Rows extends Area {
  readonly data: { readonly first: number; readonly last: number };
}

/** One of two lists or more that share a block's rows. */
export interface SideList {
  readonly left: number;
  readonly right: number;
  /** The last row it fills a cell in. */
  readonly last: number;
  /** Its last row is its total, under which no row of its own goes. */
  readonly totalled: boolean;
}

const rowsOf = (a: Area): number[] => Array.from({ length: a.bottom - a.top + 1 }, (_, k) => a.top + k);

/**
 * The columns of each table in a region: past a column with nothing in any row, one that begins with a column of texts,
 * its own rows' names, is a table beside the first, while figures there are more of the same rows'.
 */
export function tablesIn(s: SheetModel, r: Rows): number[][] {
  const rows = rowsOf(r);
  const runs: number[][] = [];
  for (let col = r.left; col <= r.right; col++) {
    if (!rows.some((row) => isFilled(s.cells.get(row, col)))) runs.push([]);
    else (runs.at(-1) ?? runs[runs.push([]) - 1])?.push(col);
  }
  const named = (col: number): boolean => {
    const cells = rows.slice(r.data.first - r.top, r.data.last - r.top + 1).map((row) => s.cells.get(row, col));
    const own = cells.filter(isFilled);
    return own.length > 0 && own.every((c) => c?.input.kind === "text");
  };
  const tables: number[][] = [];
  for (const run of runs) {
    const [first] = run;
    const last = tables.at(-1);
    if (first === undefined) continue;
    if (last === undefined || (run.length > 1 && named(first))) tables.push([...run]);
    else last.push(...run);
  }
  return tables;
}

/** The lists side by side in a block's rows, from the left; none where it is one list. */
export function sideLists(s: SheetModel, model: WorkbookModel, b: Rows): SideList[] {
  const tables = tablesIn(s, b);
  if (tables.length < 2) return [];
  return tables.map((cols) => {
    const [left, right] = [cols[0] ?? b.left, cols.at(-1) ?? b.right];
    const last = rowsOf(b).findLast((row) => cols.some((col) => isFilled(s.cells.get(row, col)))) ?? b.top;
    const label = cols.map((col) => s.cells.get(last, col)).find((c) => c !== undefined && isFilled(c));
    return { left, right, last, totalled: label !== undefined && TOTAL_LABEL.test(shownText(label, model).shown) };
  });
}

const columns = (l: SideList): string => `${columnLetters(l.left)} to ${columnLetters(l.right)}`;
const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/** The line under the heading of a block that ends on row `bottom` that says which lists it holds; none for one. */
export function listsSaid(lists: readonly SideList[], bottom: number): string[] {
  const [, ...beside] = lists;
  const [first] = beside;
  if (first === undefined) return [];
  const one = beside.length === 1;
  const past = one ? `the empty column ${columnLetters(first.left - 1)}` : "an empty column each";
  const own = `${listed(beside.map(columns))}, past ${past}, are ${one ? "a list" : "lists"} of their own: a row put in, deleted or sorted moves ${one ? "its" : "their"} cells too`;
  const ends = lists
    .filter((l) => l.last < bottom && !l.totalled)
    .map((l) => `; ${columns(l)} end on row ${l.last}, so their next row is written on row ${l.last + 1}'s line`);
  return [`# ${own}${ends.join("")}`];
}

/**
 * The list a row put in under row `after` with cells in `cols` would leave a gap in, as the rows between its last and
 * the new one hold only the list beside it; undefined where it leaves none.
 */
export function gapIn(lists: readonly SideList[], after: number, cols: readonly number[]): SideList | undefined {
  const own = lists.filter((l) => cols.some((col) => l.left <= col && col <= l.right));
  return own.every((l) => l.last < after && !l.totalled) ? own[0] : undefined;
}

/** "F to G", the columns of the lists beside `own`. */
export const besideIt = (lists: readonly SideList[], own: SideList): string =>
  listed(lists.filter((l) => l !== own).map(columns));
