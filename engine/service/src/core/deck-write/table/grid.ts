// A table's grid as one batch edits it: its column widths, and its rows of cells, each cell its XML as written or
// made, where it came from, and its spans. Rows and columns are added and deleted in the batch's order, each named by
// a cell of the table as the batch read it; a change that would cut a merge is refused, and the columns keep the
// table's width. A grid holds a cell for every column of every row, as a:tbl does.
import type { AnchorId } from "@agentic-office/types";
import type { CellLook } from "./look.ts";

export interface GridCell {
  readonly xml: string;
  readonly text: string;
  /** Its row and column in the table the batch read; null for a cell the batch made. */
  readonly origin: readonly [number, number] | null;
  readonly anchor: AnchorId | null;
  /** The look a cell beside it copies: read from the table when it is asked for, or the new cell's own. */
  readonly look: CellLook | null;
  readonly gridSpan: number;
  readonly rowSpan: number;
  readonly hMerge: boolean;
  readonly vMerge: boolean;
}
export interface GridRow {
  /** The a:tr start tag as written, without its h, which the grid writes. */
  readonly open: string;
  readonly h: number;
  readonly cells: GridCell[];
  /** Children after its cells, kept as written. */
  readonly tail: string;
  readonly origin: number | null;
}
export interface Grid {
  widths: number[];
  /** What each column's a:gridCol holds, its id among it; "" for a column the batch made. */
  readonly cols: string[];
  rows: GridRow[];
}

/** Where a line of cells goes, or why it cannot. */
export type Cut = { readonly ok: true } | { readonly ok: false; readonly why: string };
const CUT_OK: Cut = { ok: true };

/** The grid row and column of a cell the batch read, or null when an earlier op of the batch deleted it. */
export function placeOf(g: Grid, origin: readonly [number, number]): [number, number] | null {
  for (const [r, row] of g.rows.entries()) {
    const c = row.cells.findIndex((x) => x.origin?.[0] === origin[0] && x.origin[1] === origin[1]);
    if (c >= 0) return [r, c];
  }
  return null;
}

/** A row may be added at `at` (before the row now there) unless that row continues a merge from above. */
export function rowCut(g: Grid, at: number): Cut {
  const below = g.rows[at];
  if (below?.cells.some((c) => c.vMerge) === true)
    return { ok: false, why: `row ${at + 1} continues cells merged from the row above it` };
  return CUT_OK;
}

export function rowGoes(g: Grid, r: number): Cut {
  if (g.rows.length === 1) return { ok: false, why: "it is the table's only row" };
  if (g.rows[r]?.cells.some((c) => c.rowSpan > 1 || c.vMerge) === true)
    return { ok: false, why: `row ${r + 1} holds cells merged across rows` };
  return CUT_OK;
}

export function columnCut(g: Grid, at: number): Cut {
  if (g.rows.some((row) => row.cells[at]?.hMerge === true))
    return { ok: false, why: `column ${at + 1} continues cells merged from the column before it` };
  return CUT_OK;
}

export function columnGoes(g: Grid, c: number): Cut {
  if (g.widths.length === 1) return { ok: false, why: "it is the table's only column" };
  if (g.rows.some((row) => (row.cells[c]?.gridSpan ?? 1) > 1 || row.cells[c]?.hMerge === true))
    return { ok: false, why: `column ${c + 1} holds cells merged across columns` };
  return CUT_OK;
}

/** The widths scaled so they add up to `total` again. */
function kept(widths: readonly number[], total: number): number[] {
  const now = widths.reduce((s, x) => s + x, 0);
  return widths.map((x) => (now <= 0 ? total / widths.length : (x * total) / now));
}

export function addRow(g: Grid, at: number, row: GridRow): void {
  g.rows.splice(at, 0, row);
}

export function deleteRow(g: Grid, r: number): void {
  g.rows.splice(r, 1);
}

/** `width`: the new column's, the others as they are; null: a share of the table's, which stays as wide. */
export function addColumn(g: Grid, at: number, cells: readonly GridCell[], width: number | null): void {
  const total = g.widths.reduce((s, x) => s + x, 0);
  const share = width ?? total / (g.widths.length + 1);
  if (width === null) g.widths = kept(g.widths, total - share);
  g.widths.splice(at, 0, share);
  g.cols.splice(at, 0, "");
  g.rows.forEach((row, r) => {
    const cell = cells[r];
    if (cell !== undefined) row.cells.splice(at, 0, cell);
  });
}

/** `isKept`: the other columns stay as wide as they are, else the table does. */
export function deleteColumn(g: Grid, c: number, isKept: boolean): void {
  const total = g.widths.reduce((s, x) => s + x, 0);
  g.widths.splice(c, 1);
  g.cols.splice(c, 1);
  if (!isKept) g.widths = kept(g.widths, total);
  for (const row of g.rows) row.cells.splice(c, 1);
}
