// New rows between two cells of one formula take it. In a column whose cells right above and right below an insert's
// rows hold formulas of one relative form, each new cell holds that formula moved to it, as a fill down writes it; so
// does a column whose cell right above, the row the new rows take their classes from, holds a formula over its own
// row's cells alone (a row total), whatever stands below, as a block's total row does; with classes off nothing comes
// from the row above. A column whose two neighbours hold different formulas, or a formula and a value, is left empty
// and named, so the reader decides. A cell the region already fills, or the insert's values name, is neither.
import type { CellModel, SheetModel } from "../sml/index.ts";
import type { CellAt, OpId } from "@agentic-office/types";
import { shownFormula, translateFormula } from "../formula/index.ts";
import { isFilled } from "../regions/index.ts";
import type { Block, NewCell } from "./fill.ts";

/** A new cell's key in the batch's map of them: its sheet, row and column, as two sheets' inserts can share a place. */
export const newAt = (at: CellAt): string => `${String(at.sheet)}!${at.row},${at.col}`;

/** A column of an insert's new rows: filled with the formula of the cells either side, or left empty between them. */
export interface Between {
  readonly op: OpId;
  /** The new rows' first cell in the column, and their last row. */
  readonly at: CellAt;
  readonly last: number;
  readonly took: boolean;
  /** Taken from the cell above alone, whose formula reads its own row only. */
  readonly ownRow: boolean;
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

/** Whether a formula reads cells of its own row only, each by a row that moves with it, on its own sheet. */
function readsOwnRow(c: CellModel, f: NonNullable<CellModel["formula"]>): boolean {
  return (
    f.volatile === "none" &&
    f.refs.length > 0 &&
    f.refs.every(
      (r) =>
        (r.kind === "cell" || r.kind === "range") &&
        (r.sheet === null || r.sheet === c.at.sheet) &&
        r.range.top === c.at.row &&
        r.range.bottom === c.at.row &&
        !r.absolute[0] &&
        !r.absolute[2],
    )
  );
}

/** The cell right above a rows insert's new lines in `col` when it and the cell right below hold one formula's form. */
export function oneFormAround(sheet: SheetModel, b: Block, col: number): CellAt | null {
  const up = sheet.cells.get(b.first - 1, col);
  const [fa, fz] = [formulaOf(up), formulaOf(sheet.cells.get(b.last + 1, col))];
  return up !== undefined && fa != null && fz != null && fa.relative === fz.relative ? up.at : null;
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
  const [fa, fz] = [formulaOf(up), formulaOf(down)];
  if (up === undefined || fa === undefined) return null;
  const same = fa !== null && fz != null && fa.relative === fz.relative;
  const ownRow = !same && classes && fa !== null && readsOwnRow(up, fa);
  const one = { op: b.op, at: { sheet: sheet.key, row: b.first, col }, last: b.last, ownRow };
  if (fa === null || (!same && !ownRow)) {
    if (fz === undefined || (fa === null && fz === null)) return null;
    if (!isFilled(up) || down === undefined || !isFilled(down)) return null;
    return { ...one, took: false, value: fa === null ? "above" : fz === null ? "below" : null };
  }
  const made: NewCell[] = [];
  for (let row = b.first; row <= b.last; row++) {
    const text = translateFormula(fa.stored, up.at, { row, col })?.text;
    if (text === undefined) return null;
    const cell = { sheet: sheet.key, row, col };
    const xf = out.get(newAt(cell))?.xf ?? up.xf;
    const input = { kind: "formula", text: `=${shownFormula(text)}` } as const;
    const change = { at: cell, xf, content: { kind: "formula", stored: text } as const };
    made.push({ op: b.op, at: cell, xf, input, change, how: "filled" });
  }
  for (const m of made) out.set(newAt(m.at), m);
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
  const skip = named(b);
  const near = [...sheet.cells.row(b.first - 1), ...sheet.cells.row(b.last + 1)];
  const cols = new Set(near.map((c) => c.at.col));
  const res: Between[] = [];
  for (const col of [...cols].toSorted((x, y) => x - y)) {
    const first = { sheet: sheet.key, row: b.first, col };
    if (skip.has(col) || out.get(newAt(first))?.how === "filled") continue;
    const r = column(sheet, b, col, out, classes);
    if (r !== null) res.push(r);
  }
  return res;
}
