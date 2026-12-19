// A look over whole columns or whole rows, as Excel gives one (ECMA-376 Part 1, 18.3.1.13 col, 18.3.1.73 row): each
// column's <col> style or each row's s, and a cell only where those leave the look unseen. A cell's own look is drawn
// over its row's, and a row's over its column's, so the look also goes on every cell the sheet or the batch holds in
// those lines, and on each empty cell where a line of the other axis that has a look of its own crosses them. It is
// never written cell by cell down to the sheet's last row or across to its last column.
import {
  MAX_COLS,
  MAX_ROWS,
  type Area,
  type CellAt,
  type RangeAt,
  type XfIndex,
} from "@agentic-office/types";
import type { SheetModel } from "../sml/index.ts";
import type { LineAt, LineWrite } from "./context.ts";

export type Axis = LineAt["axis"];

/** The axis whose lines a range covers whole: "cols" for B:D, "rows" for 3:5; null for a block of cells. */
export function wholeAxis(r: Area): Axis | null {
  if (r.top === 1 && r.bottom === MAX_ROWS) return "cols";
  return r.left === 1 && r.right === MAX_COLS ? "rows" : null;
}

const keyOf = (l: LineAt): string => `${String(l.sheet)}|${l.axis}|${l.n}`;

/** The looks of a sheet's whole lines as a batch leaves them so far: this op's, an earlier op's, else the file's. */
export class LineLooks {
  readonly #mine = new Map<string, LineWrite>();
  readonly #before: ReadonlyMap<string, LineWrite>;

  constructor(before: readonly LineWrite[]) {
    this.#before = new Map(before.map((w) => [keyOf(w.line), w] as const));
  }

  /** The look the line gives its empty cells; null when it has none of its own. */
  xf(sheet: SheetModel, line: LineAt): XfIndex | null {
    const k = keyOf(line);
    const planned = this.#mine.get(k) ?? this.#before.get(k);
    if (planned !== undefined) return planned.xf;
    return (line.axis === "rows" ? sheet.rows : sheet.cols).get(line.n)?.xf ?? null;
  }

  /** Where a cell's look starts: its own, else its row's, else its column's. */
  start(sheet: SheetModel, at: CellAt): XfIndex {
    const c = sheet.cells.get(at.row, at.col);
    if (c !== undefined) return c.xf;
    const line = (axis: Axis, n: number): XfIndex | null =>
      this.xf(sheet, { sheet: at.sheet, axis, n });
    return line("rows", at.row) ?? line("cols", at.col) ?? (0 as XfIndex);
  }

  set(w: LineWrite): void {
    this.#mine.set(keyOf(w.line), w);
  }

  /** The lines of `axis` on the sheet with a look of their own, the batch's included. */
  styled(sheet: SheetModel, axis: Axis): number[] {
    const out = new Set<number>();
    for (const [n, p] of axis === "rows" ? sheet.rows : sheet.cols) if (p.xf !== null) out.add(n);
    for (const w of [...this.#before.values(), ...this.#mine.values()])
      if (w.line.sheet === sheet.key && w.line.axis === axis) out.add(w.line.n);
    return [...out];
  }

  get writes(): LineWrite[] {
    return [...this.#mine.values()];
  }
}

const inside = (r: RangeAt, at: CellAt): boolean =>
  at.row >= r.top && at.row <= r.bottom && at.col >= r.left && at.col <= r.right;

/**
 * The cells a look over whole lines writes besides the lines: those the sheet holds in them, those `written` (the
 * batch's and the op's own so far), and each empty cell where a line of the other axis gives it a look other than
 * the one its own line starts from: a row's look hides a column's, so a column's look reaches no such cell alone.
 */
export function lineCells(
  sheet: SheetModel,
  r: RangeAt,
  axis: Axis,
  written: readonly CellAt[],
  looks: LineLooks,
): CellAt[] {
  const out = new Map<string, CellAt>();
  const add = (row: number, col: number): void => {
    out.set(`${row},${col}`, { sheet: sheet.key, row, col });
  };
  for (const row of sheet.cells.rowNumbers())
    if (row >= r.top && row <= r.bottom)
      for (const c of sheet.cells.row(row)) if (inside(r, c.at)) add(row, c.at.col);
  for (const at of written) if (at.sheet === sheet.key && inside(r, at)) add(at.row, at.col);
  const across: Axis = axis === "cols" ? "rows" : "cols";
  const own = (at: CellAt): XfIndex => {
    const n = axis === "cols" ? at.col : at.row;
    return looks.xf(sheet, { sheet: sheet.key, axis, n }) ?? (0 as XfIndex);
  };
  const crossing = (row: number, col: number): void => {
    const at = { sheet: sheet.key, row, col };
    if (looks.start(sheet, at) !== own(at)) add(row, col);
  };
  for (const n of looks.styled(sheet, across)) {
    // A column of the plain look shows nothing that a row's look would hide.
    if (across === "cols" && looks.xf(sheet, { sheet: sheet.key, axis: across, n }) === 0) continue;
    if (axis === "cols") for (let col = r.left; col <= r.right; col++) crossing(n, col);
    else for (let row = r.top; row <= r.bottom; row++) crossing(row, n);
  }
  return [...out.values()];
}

/** The lines a range covers whole along `axis`, each with its first cell, which a target's look takes as its own. */
export function linesOf(r: RangeAt, axis: Axis): { readonly line: LineAt; readonly at: CellAt }[] {
  const [first, last] = axis === "cols" ? [r.left, r.right] : [r.top, r.bottom];
  const out: { line: LineAt; at: CellAt }[] = [];
  for (let n = first; n <= last; n++)
    out.push({
      line: { sheet: r.sheet, axis, n },
      at: { sheet: r.sheet, row: axis === "rows" ? n : 1, col: axis === "cols" ? n : 1 },
    });
  return out;
}
