// New rows between two cells of one formula take it. In a column whose cells right above and right below an insert's
// rows hold formulas of one relative form, each new cell holds that formula moved to it, as a fill down writes it; a
// column whose two neighbours hold different formulas, or a formula and a value, is left empty and named, so the
// reader decides. A cell the region already fills, or the insert's values name, is neither.
import type { CellModel, SheetModel } from "../sml/index.ts";
import type { CellAt, OpId } from "@agentic-office/types";
import { shownFormula, translateFormula } from "../formula/index.ts";
import { isFilled } from "../regions/index.ts";
import type { Block, NewCell } from "./fill.ts";

/** A column of an insert's new rows: filled with the formula of the cells either side, or left empty between them. */
export interface Between {
  readonly op: OpId;
  /** The new rows' first cell in the column, and their last row. */
  readonly at: CellAt;
  readonly last: number;
  readonly took: boolean;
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
): Between | null {
  const [up, down] = [sheet.cells.get(b.first - 1, col), sheet.cells.get(b.last + 1, col)];
  const [fa, fz] = [formulaOf(up), formulaOf(down)];
  if (fa === undefined || fz === undefined || (fa === null && fz === null)) return null;
  if (up === undefined) return null;
  const at = { sheet: sheet.key, row: b.first, col };
  const one = { op: b.op, at, last: b.last };
  if (fa === null || fz === null || fa.relative !== fz.relative) {
    if (!isFilled(up) || !isFilled(down)) return null;
    return { ...one, took: false, value: fa === null ? "above" : fz === null ? "below" : null };
  }
  const made: NewCell[] = [];
  for (let row = b.first; row <= b.last; row++) {
    const text = translateFormula(fa.stored, up.at, { row, col })?.text;
    if (text === undefined) return null;
    const cell = { sheet: sheet.key, row, col };
    const xf = out.get(`${row},${col}`)?.xf ?? up.xf;
    const input = { kind: "formula", text: `=${shownFormula(text)}` } as const;
    const change = { at: cell, xf, content: { kind: "formula", stored: text } as const };
    made.push({ op: b.op, at: cell, xf, input, change, how: "filled" });
  }
  for (const m of made) out.set(`${m.at.row},${m.at.col}`, m);
  return { ...one, took: true, value: null };
}

/** The columns of a rows insert between two formulas, each filled or left empty; cells filled go into `out`. */
export function between(sheet: SheetModel, b: Block, out: Map<string, NewCell>): Between[] {
  if (b.insert.axis !== "rows" || b.first < 2) return [];
  const skip = named(b);
  const near = [...sheet.cells.row(b.first - 1), ...sheet.cells.row(b.last + 1)];
  const cols = new Set(near.map((c) => c.at.col));
  const res: Between[] = [];
  for (const col of [...cols].toSorted((x, y) => x - y)) {
    if (skip.has(col) || out.get(`${b.first},${col}`)?.how === "filled") continue;
    const r = column(sheet, b, col, out);
    if (r !== null) res.push(r);
  }
  return res;
}
