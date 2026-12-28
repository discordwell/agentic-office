// Widths after a column edit. Word sizes a row by its cells' w:tcW, not by the grid: a dxa cell after pct cells that
// still sum to 5000 draws a few characters wide and can push the table to the next page. So the grid keeps its
// total, shared by what each column's text needs, and a row whose cells share one fixed unit keeps that unit and its
// sum, each cell taking its share of the new grid. A row of no one fixed unit keeps its cells' widths, and a new cell
// there is dxa.
import { cellWidth, rowWidth, type FixedWidth, type Named } from "../wml/index.ts";
import { fitted, overBy, shares } from "./table-fit.ts";
import type { GridSlot } from "./table-grid.ts";
import { spanProps, widthMarkup } from "./table-props.ts";

export const sum = (xs: readonly number[]): number => xs.reduce((a, b) => a + b, 0);

/** A column's need across, with its cells' side margins: its longest word (its floor) and its longest line. */
export interface ColumnNeed {
  readonly floor: number;
  readonly natural: number;
}

/** About an em at 11 pt: the most a column gets above its share by text, so a column of figures has room to spare. */
const AIR = 220;

/**
 * The grid after a column add, `needs` holding each column of the new grid's, at the old grid's total. Each column
 * gets its floor, and the rest goes by how far its longest line runs past its floor, plus an em of air: a column of
 * figures gets its floor and a little, a column of sentences most of the rest. When every line fits, each column gets
 * its line and the rest in proportion; when the floors do not fit, the widest columns give way.
 */
export function gridWithColumns(old: readonly number[], needs: readonly ColumnNeed[]): number[] {
  const total = sum(old);
  const floors = needs.map((x) => x.floor);
  if (overBy(floors, total) > 0) return fitted(floors, floors, total);
  const lines = needs.map((x) => x.natural);
  if (sum(lines) <= total) return shares(lines, total);
  const above = shares(
    needs.map((x) => x.natural - x.floor + AIR),
    total - sum(floors),
  );
  return floors.map((f, k) => f + (above[k] ?? 0));
}

/** The grid after grid columns `from` to `to` (from 1) go: the others widened in proportion to the old total. */
export const gridWithout = (old: readonly number[], from: number, to: number): number[] =>
  shares([...old.slice(0, from - 1), ...old.slice(to)], sum(old));

/** A cell of a row after a column edit: an old cell, or a new one (null), by its first grid column and span. */
export interface Placed {
  readonly old: GridSlot | null;
  readonly first: number;
  readonly span: number;
}

/** A placed cell and its width after the edit; null keeps an old cell's width (a row of no one fixed unit). */
export interface Sized extends Placed {
  readonly width: FixedWidth | null;
}

/**
 * Each placed cell's width in the unit row `cells` used before the edit (old cells, the ones the edit deletes
 * included): its share, by the grid widths it covers in `grid`, of the row's sum, which grows or shrinks with what the
 * row covers of the table where it leaves columns out (`old`: the grid's widths before). With no one fixed unit, a
 * new cell takes its grid width in dxa, and so does an old one of a set width where no other is in shares of the table;
 * else it keeps its own.
 */
export function sized(
  n: Named,
  cells: readonly GridSlot[],
  placed: readonly Placed[],
  grid: readonly number[],
  old?: readonly number[],
): Sized[] {
  const covered = placed.map((p) => sum(grid.slice(p.first - 1, p.first - 1 + p.span)));
  const row = rowWidth(
    n,
    cells.map((s) => s.w.at),
  );
  if (row === null) {
    // Of cells of which some leave their width to Word, those that set one give way to the new one all the same.
    const units = new Set(cells.flatMap((s) => cellWidth(n, s.w.at)?.unit ?? []));
    const gives = (p: Placed): boolean => p.old === null || (!units.has("pct") && cellWidth(n, p.old.w.at) !== null);
    return placed.map((p, k) => ({ ...p, width: gives(p) ? { unit: "dxa", value: covered[k] ?? 0 } : null }));
  }
  const had = old === undefined ? 0 : sum(cells.map((s) => sum(old.slice(s.column - 1, s.column - 1 + s.span))));
  // A cell wider than the columns it covers, as a program's can be, takes the row no further than the table goes.
  const most = Math.max(row.value, row.unit === "pct" ? 5000 : sum(grid));
  const widths = shares(covered, had === 0 ? row.value : Math.min(most, Math.round((row.value * sum(covered)) / had)));
  return placed.map((p, k) => ({ ...p, width: { unit: row.unit, value: widths[k] ?? 0 } }));
}

/** A new cell's w:tcW, in the prefix of cell `tc`'s part. */
export const newWidth = (n: Named, tc: number, s: Sized): string =>
  s.width === null ? "" : widthMarkup(n, tc, s.width.unit, s.width.value);

/** An old cell's new properties when its span or width changes, else null; `delta` widens a dxa cell kept as it was. */
export function resized(n: Named, s: Sized, delta: number): string | null {
  const cell = s.old;
  if (cell === null) return null;
  const was = cellWidth(n, cell.w.at);
  const now = s.width;
  const same = now === null || (was?.unit === now.unit && was.value === now.value);
  if (s.span === cell.span && same) return null;
  const tcW = now === null ? null : widthMarkup(n, cell.w.at, now.unit, now.value);
  return spanProps(n, cell.w.at, s.span, now === null ? delta : 0, tcW);
}
