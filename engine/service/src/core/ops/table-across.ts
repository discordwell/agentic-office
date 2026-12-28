// Cells merged across columns as a new row and new columns make them (NewBlock.covered): each new cell's columns, its
// width of the row's, and where a row's old and new cells stand after new columns.
import { rowWidth, type Named } from "../wml/index.ts";
import { isCell, type ColumnSlot } from "./table-column.ts";
import { shares } from "./table-fit.ts";
import type { GridRow } from "./table-grid.ts";
import type { ColumnsPlan } from "./table-insert.ts";
import { cellProps, downMarkup, spanMarkup, widthMarkup } from "./table-props.ts";
import type { PlannedRow } from "./table-rows.ts";
import { sum, type Placed } from "./table-widths.ts";

/** The properties of each cell of a new row merged across columns: its columns, their width of the copied row's, its fill. */
export function wideCells(n: Named, r: PlannedRow, fills: PlannedRow["fills"], grid: readonly number[]): string[] {
  const row = rowWidth(n, r.like.cells.map((s) => s.w.at));
  const first = (m: { readonly column: number }): number => r.like.skipped + m.column - 1;
  const wide = (r.made ?? []).map((m) => sum(grid.slice(first(m), first(m) + m.span)));
  const widths = row === null ? wide : shares(wide, row.value);
  return (r.made ?? []).map((m, k) => {
    const at = r.like.cells[m.like]?.w.at ?? -1;
    const tcW = widthMarkup(n, at, row?.unit ?? "dxa", widths[k] ?? 0);
    const down = downMarkup(n, at, r.merges[k] ?? null);
    return cellProps(n, at, `${tcW}${spanMarkup(n, at, m.span)}${down}`, fills?.[k] ?? null);
  });
}

/** The new columns a row has a cell of its own in, each with the columns after it that cell covers (NewBlock.covered). */
export function ownColumns(plan: ColumnsPlan, k: number): { readonly j: number; readonly span: number }[] {
  const joins = plan.columns.map((_, j) => k >= 0 && plan.covered?.[j]?.[k] === true);
  return joins.flatMap((x, j) => {
    const next = joins.slice(j + 1).findIndex((y) => !y);
    return x ? [] : [{ j, span: next < 0 ? joins.length - j : next + 1 }];
  });
}

/**
 * Row `row` after a column insertion: its old cells, the spanning one wider, and the new cells `own` in their place; the
 * new columns before the first of them go to the old cell they stand after.
 */
export function placedAfter(
  row: GridRow,
  plan: ColumnsPlan,
  slot: ColumnSlot,
  own: ReturnType<typeof ownColumns>,
): Placed[] {
  const count = plan.columns.length;
  const cell = isCell(slot) ? slot.cell : null;
  const more = slot.k === "widen" ? count : slot.k === "after" ? (own[0]?.j ?? count) : 0;
  const old = row.cells.map((s): Placed => {
    if (more > 0 && s === cell) return { old: s, first: s.column, span: s.span + more };
    return { old: s, first: s.column >= plan.at ? s.column + count : s.column, span: s.span };
  });
  if (slot.k === "widen" || cell === null) return old;
  const fresh = own.map(({ j, span }): Placed => ({ old: null, first: plan.at + j, span }));
  return [...old, ...fresh].sort((a, b) => a.first - b.first);
}
