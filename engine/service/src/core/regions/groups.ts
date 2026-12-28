// Formula groups: a run down a column whose formulas share one relative form, detected from the cells and never read
// from the file, so a group written cell by cell is one group too. A run continues across a break of up to MAX_BREAK
// cells, at an edge of the data rows too, and each break is a departure.
import type { CellAt, SheetKey } from "@agentic-office/types";
import { shownFormula, translateFormula } from "../formula/index.ts";
import type { CellModel, CellStore, FormulaGroup } from "../sml/model.ts";
import { formsDown, type FormDown } from "../sml/store.ts";

/** Inferred: the longest break a run continues across. */
export const MAX_BREAK = 3;

interface Run {
  first: number;
  last: number;
  cells: number;
}
type Rows = { readonly first: number; readonly last: number };

/** The relative form of a column's formula, an array's or a member's too. */
const relativeOf = (f: FormDown): string | undefined => f.form?.relative ?? f.cell().formula?.relative;

/** The longest run of `relative` in rows first..last, gaps of at most MAX_BREAK rows inside it. */
function longestRun(store: CellStore, col: number, rows: Rows, relative: string): Run | null {
  let best = null as Run | null;
  let run = null as Run | null;
  formsDown(store, col, rows.first, rows.last, (f) => {
    if (relativeOf(f) !== relative) return;
    const r = f.row;
    if (run !== null && r - run.last - 1 <= MAX_BREAK) {
      run.last = r;
      run.cells++;
    } else run = { first: r, last: r, cells: 1 };
    if (best === null || run.cells > best.cells) best = { ...run };
  });
  return best;
}

/** The relative forms of a column's formulas over rows, most used first, ties by first use. */
function formsByUse(store: CellStore, col: number, rows: Rows): string[] {
  const n = new Map<string, number>();
  formsDown(store, col, rows.first, rows.last, (f) => {
    const rel = relativeOf(f);
    if (rel !== undefined) n.set(rel, (n.get(rel) ?? 0) + 1);
  });
  return [...n.entries()].sort((a, b) => b[1] - a[1]).map(([rel]) => rel);
}

/** How many rows above and below its own a relative form reads: "=R[-1]C+RC[-1]" reads one above. */
function rowsRead(relative: string): { above: number; below: number } {
  const offsets = [...relative.matchAll(/R\[(-?\d+)\]/gu)].map((m) => Number(m[1]));
  return { above: Math.max(0, ...offsets.map((d) => -d)), below: Math.max(0, ...offsets) };
}

/** The run's first and last rows, each moved out to the outermost entry within MAX_BREAK rows of the data's edge,
 * where the formula written there reads no row outside the data: a running total's first row is its own. A run of
 * one formula sets no pattern for the cells beside it, as a form's two values show. */
function extent(run: Run, rows: Rows, entries: ReadonlySet<number>, relative: string): Rows {
  const { above, below } = rowsRead(relative);
  let first = run.first;
  let last = run.last;
  if (run.cells < 2) return { first, last };
  if (run.first - rows.first <= MAX_BREAK)
    for (let r = run.first - 1; r >= rows.first && r - above >= rows.first; r--)
      if (entries.has(r)) first = r;
  if (rows.last - run.last <= MAX_BREAK)
    for (let r = run.last + 1; r <= rows.last && r + below <= rows.last; r++)
      if (entries.has(r)) last = r;
  return { first, last };
}

/** The run's formula as written for `row`, or null when the tokenizer cannot read it. */
function writtenFor(cell: CellModel, row: number): string | null {
  if (row === cell.at.row) return cell.input.kind === "formula" ? cell.input.text : null;
  const moved = translateFormula(
    cell.formula?.stored ?? "",
    { row: cell.at.row, col: cell.at.col },
    { row, col: cell.at.col },
  );
  return moved === null ? null : `=${shownFormula(moved.text)}`;
}

/** The column's group over its data rows: the longest run of its most used relative form, or null. `entries` of `data`
 * are the data rows that hold something and are no section heading; only they can break the run. */
export function columnGroup(
  sheet: SheetKey,
  store: CellStore,
  col: number,
  rows: Rows,
  data: { readonly entries: ReadonlySet<number> },
): FormulaGroup | null {
  const relative = formsByUse(store, col, rows)[0];
  if (relative === undefined) return null;
  const { entries } = data;
  const run = longestRun(store, col, rows, relative);
  if (run === null) return null;
  const master = store.get(run.first, col) as CellModel;
  const reach = extent(run, rows, entries, relative);
  const moved = writtenFor(master, reach.first);
  const first = moved === null ? run.first : reach.first;
  const breaks: CellAt[] = [];
  let r = first;
  const broken = (to: number): void => {
    for (; r < to; r++) if (entries.has(r)) breaks.push({ sheet, row: r, col });
  };
  formsDown(store, col, first, reach.last, (f) => {
    if (relativeOf(f) !== relative) return;
    broken(f.row);
    r = f.row + 1;
  });
  broken(reach.last + 1);
  return {
    first: { sheet, row: first, col },
    last: { sheet, row: reach.last, col },
    axis: "down",
    relative,
    firstFormula: moved ?? writtenFor(master, run.first) ?? `=${master.formula?.stored ?? ""}`,
    cells: run.cells,
    breaks,
  };
}

/** Whether the cell at `row` is one of the group's own formulas. */
export function inGroup(g: FormulaGroup | null, store: CellStore, row: number): boolean {
  if (g === null || row < g.first.row || row > g.last.row) return false;
  return store.get(row, g.first.col)?.formula?.relative === g.relative;
}
