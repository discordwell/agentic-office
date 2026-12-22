// A total among the rows of a table: a cell whose whole formula makes one figure of the rows right above it in its own
// column, =SUM(D2:D5) in D6. A formula that names the column, Harvest[Kilos], counts it with the rows it adds, unless
// its row is the table's totals row, which stands last and holds texts and formulas alone.
import type { CellAt } from "@agentic-office/types";
import { expressionOf, functionName, tokenizeFormula, type FormulaRef } from "../formula/index.ts";
import type { CellModel, FormulaInfo, SheetModel, TableModel } from "../sml/index.ts";

/** The functions that make one figure of a range, with how many arguments each has here, the range its last. */
const FIGURE: ReadonlyMap<string, number> = new Map([
  ["SUM", 1],
  ["AVERAGE", 1],
  ["COUNT", 1],
  ["COUNTA", 1],
  ["MAX", 1],
  ["MIN", 1],
  ["MEDIAN", 1],
  ["SUBTOTAL", 2],
  ["AGGREGATE", 3],
]);
/** Those that leave the totals of their own kind out of what they read. */
const PASSES_OVER: ReadonlySet<string> = new Set(["SUBTOTAL", "AGGREGATE"]);
const PLAIN: ReadonlySet<string> = new Set(["plain", "shared_master", "shared_follower"]);
const fold = (s: string): string => s.toLowerCase();

export interface OneFigure {
  readonly name: string;
  readonly of: FormulaRef;
  /** Whether it leaves out a total that does so too. */
  readonly passesOver: boolean;
}

/** What the formula makes one figure of, where it does that and nothing else; null for any other formula. */
export function oneFigure(f: FormulaInfo): OneFigure | null {
  const [of, ...more] = f.refs;
  if (of === undefined || more.length > 0 || !f.parsed || !PLAIN.has(f.storage)) return null;
  const t = tokenizeFormula(f.stored);
  const root = t.ok ? expressionOf(t.tokens) : null;
  if (root?.kind !== "call" || root.args.at(-1)?.kind !== "leaf") return null;
  const name = functionName(root.name);
  return FIGURE.get(name) === root.args.length ? { name, of, passesOver: PASSES_OVER.has(name) } : null;
}

const holds = ({ range: r }: TableModel, at: CellAt): boolean =>
  r.sheet === at.sheet && at.row >= r.top && at.row <= r.bottom && at.col >= r.left && at.col <= r.right;

/** The column of `t` that a reference of the cell `at` reads the data of, by its place; null for any other reference. */
export function columnRead(t: TableModel, r: FormulaRef, at: CellAt): number | null {
  if (r.kind !== "structured" || r.item !== "data" || r.column === null || r.toColumn !== null) return null;
  if (r.table === null ? !holds(t, at) : fold(r.table) !== fold(t.name)) return null;
  const k = t.columns.findIndex((c) => fold(c.name) === fold(r.column ?? ""));
  return k < 0 ? null : k;
}

const firstRow = (t: TableModel): number => t.range.top + (t.header ? 1 : 0);

/** The first of the rows of its column that the cell, in a row of `t`, totals down to the one above it; null for no total. */
export function totalsFrom(s: SheetModel, t: TableModel, c: CellModel): number | null {
  const f = c.formula;
  const { row, col } = c.at;
  if (f === null || f.refs.length !== 1) return null;
  // A running total has the same formula in the row above.
  if (s.cells.get(row - 1, col)?.formula?.relative === f.relative) return null;
  const [r] = f.refs;
  if (r === undefined) return null;
  if (r.kind === "structured") {
    return columnRead(t, r, c.at) === col - t.range.left && oneFigure(f) !== null ? firstRow(t) : null;
  }
  if (r.kind !== "range" || (r.sheet !== null && r.sheet !== s.key)) return null;
  const { top, left, bottom, right } = r.range;
  const above = left === col && right === col && bottom === row - 1 && top < bottom && top >= t.range.top;
  return above && oneFigure(f) !== null ? Math.max(top, firstRow(t)) : null;
}

const cellsIn = (s: SheetModel, t: TableModel, row: number): CellModel[] =>
  s.cells.row(row).filter((c) => c.at.col >= t.range.left && c.at.col <= t.range.right && c.input.kind !== "empty");

const readsOwnRow = (c: CellModel): boolean =>
  c.formula?.refs.some((r) => r.kind === "structured" && r.item === "this_row") === true;

/** Whether a totals row can hold the cell: a text of one look, or a formula of its own that names no cell of "this row". */
const held = (c: CellModel): boolean =>
  c.formula === null
    ? c.input.kind === "text"
    : c.role === "own" && c.formula.storage !== "data_table" && c.formula.parsed && !readsOwnRow(c);

/**
 * The cells of the table's last row that keep it from being its totals row, where it totals all rows above it: none, or
 * the figures typed there; null for a row that totals nothing, and for a table that has such a row or no header.
 */
export function lastRowTotals(s: SheetModel, t: TableModel): readonly CellModel[] | null {
  if (t.totals || !t.header || t.range.bottom - firstRow(t) < 1) return null;
  const cells = cellsIn(s, t, t.range.bottom);
  if (!cells.some((c) => totalsFrom(s, t, c) === firstRow(t))) return null;
  return cells.filter((c) => !held(c));
}
