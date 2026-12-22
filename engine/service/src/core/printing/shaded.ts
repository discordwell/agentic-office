// The colours of a sheet's grid on pages that hold none of its values: the bars of a plan, drawn by a colour rule or by
// fills, under the dates of the page above and beside the names of the page to the left. A cell is in the grid when its
// row and its column each hold a value somewhere on the sheet, printed or not, so a look run on over the empty rows
// and columns past a list is none. A rule counts where its formula reads other cells than the one it colours, whatever
// it gives for them; one that tests the cell itself colours an empty one by accident.
import type { CellAt, RangeAt, XfIndex } from "@agentic-office/types";
import { tokenizeFormula } from "../formula/index.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { holds } from "./measure.ts";

interface Span {
  readonly first: number;
  readonly last: number;
}

/** Paper's own colour: a fill of it shows nothing. */
const WHITE = "FFFFFF";
/** Of the rows a rule colours in one column, one in this many is given, and the last. */
const APART = 10;

/** The numbers of `list`, which is in order, from `first` to `last`. */
function within(list: readonly number[], first: number, last: number): number[] {
  const from = (n: number): number => {
    let [low, high] = [0, list.length];
    while (low < high) {
      const mid = (low + high) >> 1;
      if ((list[mid] ?? n) < n) low = mid + 1;
      else high = mid;
    }
    return low;
  };
  return first > last ? [] : list.slice(from(first), from(last + 1));
}

/** The rows and the columns of a sheet that hold a value, hidden ones left out, in order. */
function gridOf(sheet: SheetModel): { readonly rows: number[]; readonly cols: number[] } {
  const rows: number[] = [];
  const cols = new Set<number>();
  for (const r of sheet.cells.rowNumbers()) {
    if (sheet.rows.get(r)?.hidden === true) continue;
    const held = sheet.cells.row(r).filter((c) => holds(c) && sheet.cols.get(c.at.col)?.hidden !== true);
    if (held.length > 0) rows.push(r);
    for (const c of held) cols.add(c.at.col);
  }
  return { rows, cols: [...cols].sort((a, b) => a - b) };
}

/** Whether a rule's formula, written for its ranges' first cell, reads that cell. */
function readsOwn(formula: string, first: RangeAt | undefined): boolean {
  const read = tokenizeFormula(formula);
  if (!read.ok || first === undefined) return true;
  const [row, col] = [first.top, first.left];
  return read.tokens.list.some((t) => {
    if (t.kind !== "ref" || t.prefix !== null) return false;
    const { target } = t;
    if (target.kind === "cell") return target.a.row.n === row && target.a.col.n === col;
    if (target.kind !== "area") return false;
    const [rows, cols] = [
      [target.a.row.n, target.b.row.n],
      [target.a.col.n, target.b.col.n],
    ];
    return row >= Math.min(...rows) && row <= Math.max(...rows) && col >= Math.min(...cols) && col <= Math.max(...cols);
  });
}

/**
 * The empty coloured cells of the grid on the page of columns `across` and rows `down`: every one with a fill of its
 * own, or enough of those a rule can colour that each column of them has one on a page of its rows, wherever another
 * program breaks its pages.
 */
export function shadedOn(model: WorkbookModel, sheet: SheetModel): (across: Span, down: Span) => CellAt[] {
  const grid = gridOf(sheet);
  const ruled = sheet.conditional
    .filter((f) => f.rules.some((r) => r.type === "expression" && !readsOwn(r.formulas[0] ?? "", f.at[0])))
    .flatMap((f) => f.at);
  const empty = (row: number, col: number): boolean => !holds(sheet.cells.get(row, col));
  const filled = (row: number, col: number): boolean => {
    const xf = sheet.cells.get(row, col)?.xf ?? (0 as XfIndex);
    return (model.styles.classOf(xf)?.fill ?? WHITE).toUpperCase() !== WHITE;
  };
  return (across, down) => {
    const rows = within(grid.rows, down.first, down.last);
    const cols = within(grid.cols, across.first, across.last);
    const out = new Map<string, CellAt>();
    const add = (row: number, col: number): void => {
      if (empty(row, col)) out.set(`${row},${col}`, { sheet: sheet.key, row, col });
    };
    for (const row of rows) for (const col of cols) if (filled(row, col)) add(row, col);
    for (const a of ruled) {
      const its = within(rows, a.top, a.bottom).filter((_, k, all) => k % APART === 0 || k === all.length - 1);
      for (const row of its) for (const col of within(cols, a.left, a.right)) add(row, col);
    }
    return [...out.values()];
  };
}
