// New rows between two cells of one formula take it. In a column whose cells right above and right below an insert's
// rows hold formulas of one relative form, each new cell holds that formula moved to it, as a fill down writes it; so
// does a column whose cell right above, the row the new rows take their classes from, holds a formula over its own
// row's cells alone (a row total), whatever stands below, as a block's total row does, or one over its own row's and
// fixed cells that the row above it holds too, the end of a block's column; and so does a column whose
// cell right below totals the rows above, the new ones now among them (widen.ts), as the new rows are rows of that
// block; with classes off nothing comes from the row above. A column whose two neighbours hold different formulas,
// or a formula and a value, is left empty and named, so the reader decides. A cell the region already fills, or the
// insert's values name, is neither. The cells around are those the insert put the rows between: where the same batch
// deletes the row above or the row below, the formula they held then, moved as the batch moves the cells it reads
// (`aroundOf`).
import type { CellModel, SheetModel } from "../sml/index.ts";
import type { CellAt, OpId, XfIndex } from "@agentic-office/types";
import { shownFormula, translateFormula } from "../formula/index.ts";
import { isFilled } from "../regions/index.ts";
import { columnsBeside, type Block, type NewCell } from "./fill.ts";

/** A new cell's key in the batch's map of them: its sheet, row and column, as two sheets' inserts can share a place. */
export const newAt = (at: CellAt): string => `${String(at.sheet)}!${at.row},${at.col}`;

/**
 * Why new cells take the formula of the cell above alone: it reads its own row only; it reads its own row and fixed
 * cells, and the cell above it holds it too; or the cell below totals them.
 */
export type Above = "row" | "run" | "total";

/** A column of an insert's new rows: filled with the formula of the cells either side, or left empty between them. */
export interface Between {
  readonly op: OpId;
  /** The new rows' first cell in the column, and their last row. */
  readonly at: CellAt;
  readonly last: number;
  readonly took: boolean;
  /** Taken from the cell above alone: "row", whose formula reads its own row only; "run", whose formula the cell
   * above it holds too; "total", a row of the block whose total stands right below the new rows; null when taken from
   * the cells above and below. */
  readonly above: Above | null;
  /** Left empty beside a value: the neighbour that holds it. */
  readonly value: "above" | "below" | null;
}

const MOVABLE = new Set(["plain", "shared_master", "shared_follower"]);

/** The cell's formula when a fill down could move it; null for a value or none, undefined for one it cannot. */
function formulaOf(c: CellModel | undefined): CellModel["formula"] | undefined {
  if (c?.formula == null) return null;
  const f = c.formula;
  return c.role === "own" && MOVABLE.has(f.storage) && f.parsed ? f : undefined;
}

type Ref = NonNullable<CellModel["formula"]>["refs"][number];

/** Whether a reference names cells of the formula's own row, by a row that moves with it, on its own sheet. */
const ownRow = (c: CellModel, r: Ref): boolean =>
  (r.kind === "cell" || r.kind === "range") &&
  (r.sheet === null || r.sheet === c.at.sheet) &&
  r.range.top === c.at.row &&
  r.range.bottom === c.at.row &&
  !r.absolute[0] &&
  !r.absolute[2];

/** Whether a reference names the same cells from every row: `$B$1`, `Rates!C$4`, a defined name. */
const fixed = (r: Ref): boolean =>
  r.kind === "name" || ((r.kind === "cell" || r.kind === "range") && r.absolute[0] && r.absolute[2]);

/** Whether a formula reads cells of its own row only. */
const readsOwnRow = (c: CellModel, f: NonNullable<CellModel["formula"]>): boolean =>
  f.volatile === "none" && f.refs.length > 0 && f.refs.every((r) => ownRow(c, r));

/** Whether a formula of its own row's and fixed cells ends a run down its column: the cell above holds its form too. */
const endsRun = (sheet: SheetModel, c: CellModel, f: NonNullable<CellModel["formula"]>): boolean =>
  f.volatile === "none" &&
  f.refs.some((r) => ownRow(c, r)) &&
  f.refs.every((r) => ownRow(c, r) || fixed(r)) &&
  formulaOf(sheet.cells.get(c.at.row - 1, c.at.col))?.relative === f.relative;

/** Whether a formula totals the new rows with the rows above them: it reads a range of its own column that ends at
 * the last new row and starts above the first. */
function totalsNew(c: CellModel, f: NonNullable<CellModel["formula"]>, b: Block): boolean {
  return f.refs.some(
    (r) =>
      r.kind === "range" &&
      (r.sheet === null || r.sheet === c.at.sheet) &&
      r.range.left === c.at.col &&
      r.range.right === c.at.col &&
      r.range.bottom === b.last &&
      r.range.top < b.first,
  );
}

/** A formula as stored, and the cell it is written for, which a fill down moves it from. */
export interface Source {
  readonly stored: string;
  /** Whether it is entered as an array formula in its cell. */
  readonly array?: boolean;
  readonly at: CellAt;
}

/**
 * Of a rows insert of `delta` rows at row `at`, as the batch has just made them: each column whose cells right above
 * and below hold one formula's form, with that formula as the first new row's cell would hold it. Where the batch
 * has just deleted the rows below, `gone` is the sheet before that delete, whose row `at` was the row below.
 */
export function aroundOf(
  sheet: SheetModel,
  at: number,
  delta: number,
  gone: SheetModel | null,
): ReadonlyMap<number, string> {
  const out = new Map<number, string>();
  if (at < 2) return out;
  const below = (col: number): CellModel | undefined =>
    gone === null ? sheet.cells.get(at + delta, col) : gone.cells.get(at, col);
  for (const up of sheet.cells.row(at - 1)) {
    const [fa, fz] = [formulaOf(up), formulaOf(below(up.at.col))];
    if (fa == null || fz == null || fa.relative !== fz.relative) continue;
    const text = translateFormula(fa.stored, up.at, { row: at, col: up.at.col })?.text;
    if (text !== undefined) out.set(up.at.col, text);
  }
  return out;
}

/** The formula a rows insert's new lines in `col` take from the cells right above and below when they hold one form. */
export function oneFormAround(sheet: SheetModel, b: Block, col: number): Source | null {
  const held = b.around?.get(col);
  if (held !== undefined) return { stored: held, at: { sheet: sheet.key, row: b.first, col } };
  const up = sheet.cells.get(b.first - 1, col);
  const [fa, fz] = [formulaOf(up), formulaOf(sheet.cells.get(b.last + 1, col))];
  const same = up !== undefined && fa != null && fz != null && fa.relative === fz.relative;
  return same ? { stored: fa.stored, at: up.at } : null;
}

/**
 * The formula of the run of rows new rows in `col` are put at the end or the start of: that of the cell right above,
 * which the cell above it holds too, else that of the cell right below, which the cell below it holds too.
 */
export function runBeside(sheet: SheetModel, b: Block, col: number): Source | null {
  for (const [row, step] of [[b.first - 1, -1], [b.last + 1, 1]] as const) {
    const c = sheet.cells.get(row, col);
    const f = formulaOf(c);
    if (c !== undefined && f != null && formulaOf(sheet.cells.get(row + step, col))?.relative === f.relative)
      return { stored: f.stored, at: c.at };
  }
  return null;
}

/** The new cells of `col` filled down from `from` into `out`, each with its look or `xf`; false when one cannot be. */
function filledDown(
  b: Block,
  col: number,
  from: Source,
  xf: XfIndex,
  out: Map<string, NewCell>,
): boolean {
  const made: NewCell[] = [];
  for (let row = b.first; row <= b.last; row++) {
    const text = translateFormula(from.stored, from.at, { row, col })?.text;
    if (text === undefined) return false;
    const cell = { sheet: from.at.sheet, row, col };
    const look = out.get(newAt(cell))?.xf ?? xf;
    const input = { kind: "formula", text: `=${shownFormula(text)}` } as const;
    const change = { at: cell, xf: look, content: { kind: "formula", stored: text } as const };
    made.push({ op: b.op, at: cell, xf: look, input, change, how: "filled" });
  }
  for (const m of made) out.set(newAt(m.at), m);
  return true;
}

/** The columns the insert's values name, in the batch's coordinates. */
function named(b: Block): Set<number> {
  const out = new Set<number>();
  for (const record of b.insert.values ?? [])
    for (const key of Object.keys(record)) {
      const col = b.place(Number(key));
      if (col !== null) out.add(col);
    }
  return out;
}

/** One column: its new cells filled into `out` when its neighbours hold one formula; what was done, or null. */
function column(
  sheet: SheetModel,
  b: Block,
  col: number,
  out: Map<string, NewCell>,
  classes: boolean,
): Between | null {
  const [up, down] = [sheet.cells.get(b.first - 1, col), sheet.cells.get(b.last + 1, col)];
  const held = b.around?.get(col);
  if (held !== undefined) {
    const from = { stored: held, at: { sheet: sheet.key, row: b.first, col } };
    if (!filledDown(b, col, from, down?.xf ?? (0 as XfIndex), out)) return null;
    return { op: b.op, at: from.at, last: b.last, above: null, took: true, value: null };
  }
  const [fa, fz] = [formulaOf(up), formulaOf(down)];
  if (up === undefined || fa === undefined) return null;
  const same = fa !== null && fz != null && fa.relative === fz.relative;
  const alone = !same && classes && fa !== null;
  const above: Above | null =
    alone && readsOwnRow(up, fa)
      ? "row"
      : alone && endsRun(sheet, up, fa)
        ? "run"
        : alone && down?.formula != null && totalsNew(down, down.formula, b)
          ? "total"
          : null;
  const one = { op: b.op, at: { sheet: sheet.key, row: b.first, col }, last: b.last, above };
  if (fa === null || (!same && above === null)) {
    if (fz === undefined || (fa === null && fz === null)) return null;
    if (!isFilled(up) || down === undefined || !isFilled(down)) return null;
    return { ...one, took: false, value: fa === null ? "above" : fz === null ? "below" : null };
  }
  if (!filledDown(b, col, { stored: fa.stored, at: up.at }, up.xf, out)) return null;
  return { ...one, took: true, value: null };
}

/** The columns of a rows insert between two formulas, each filled or left empty; cells filled go into `out`. */
export function between(
  sheet: SheetModel,
  b: Block,
  out: Map<string, NewCell>,
  classes: boolean,
): Between[] {
  if (b.insert.axis !== "rows" || b.first < 2) return [];
  const [skip, past] = [named(b), columnsBeside(b)];
  const near = [...sheet.cells.row(b.first - 1), ...sheet.cells.row(b.last + 1)];
  const cols = new Set([...near.map((c) => c.at.col), ...(b.around?.keys() ?? [])]);
  const res: Between[] = [];
  for (const col of [...cols].toSorted((x, y) => x - y)) {
    const first = { sheet: sheet.key, row: b.first, col };
    if (skip.has(col) || past(col) || out.get(newAt(first))?.how === "filled") continue;
    const r = column(sheet, b, col, out, classes);
    if (r !== null) res.push(r);
  }
  return res;
}
