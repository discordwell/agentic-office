// A sheet put into another form: a log typed in blocks of a month each, made into one table with real dates. Its rows
// stand in the new sheet with their cells in another order, and typed totals are left behind on purpose.
import type { CellModel, SheetModel } from "../../core/sml/index.ts";
import { textOf } from "./book-things.ts";

/** The share of a sheet's rows that stand in another, from which on it was made into that one, and the fewest. */
const MOST = 0.8;
const FEWEST = 5;
/** So many rows are looked at. */
const ROWS = 1000;

/** What a cell holds, as one compares it: a figure as it is, words in small letters with one space between. */
export const valueOf = (c: CellModel): string => (c.input.kind === "number" ? String(c.input.n) : textOf(c).replace(/\s+/gu, " ").trim().toLowerCase());
const rowsOf = (s: SheetModel): ReadonlySet<string>[] => s.cells.rowNumbers().map((r) => new Set(s.cells.row(r).map(valueOf).filter((v) => v !== "")));

/** Whether most rows of `s` stand in `x`, each with more than half of its values in one row there. */
export function recastIn(s: SheetModel, x: SheetModel): boolean {
  const own = rowsOf(s).filter((r) => r.size > 1).slice(0, ROWS);
  if (own.length < FEWEST) return false;
  const holding = new Map<string, number[]>();
  for (const [k, row] of rowsOf(x).entries())
    for (const v of row) {
      const at = holding.get(v);
      if (at === undefined) holding.set(v, [k]);
      else at.push(k);
    }
  const stands = (row: ReadonlySet<string>): boolean => {
    const hits = new Map<number, number>();
    for (const v of row) for (const k of holding.get(v) ?? []) hits.set(k, (hits.get(k) ?? 0) + 1);
    return [...hits.values()].some((n) => n * 2 > row.size);
  };
  return own.filter(stands).length >= own.length * MOST;
}
