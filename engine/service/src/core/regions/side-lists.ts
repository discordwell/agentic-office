// Lists that stand side by side in the same rows, as a block of settings past an empty column beside a table: which
// columns are each one's own, and where each of them ends.
import { type Area } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { isFilled } from "./grid.ts";
import { TOTAL_LABEL } from "./scan.ts";
import { shownText } from "./shown.ts";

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
 * its own rows' names, is a table beside the first, while figures there, and formulas over the first one's cells of
 * their own row, are more of the same rows'.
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
  // One formula down the first two rows: a lone one may read what happens to stand beside it.
  const { first: top } = r.data;
  const reads = (run: readonly number[], cols: readonly number[]): boolean =>
    run.some((col) => {
      const [f, next] = [s.cells.get(top, col)?.formula, top < r.data.last ? s.cells.get(top + 1, col)?.formula : null];
      return f != null && f.relative === next?.relative && f.refs.some((x) => (x.kind === "cell" || x.kind === "range") && x.sheet === null && !x.absolute[0] && x.range.top === top && x.range.bottom === top && cols.some((c) => x.range.left <= c && c <= x.range.right));
    });
  const tables: number[][] = [];
  for (const run of runs) {
    const [first] = run;
    const last = tables.at(-1);
    if (first === undefined) continue;
    if (last === undefined || (run.length > 1 && named(first) && !reads(run, last) && !reads(last, run))) tables.push([...run]);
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
