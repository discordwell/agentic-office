// A column of a table: the place a new column takes in each row, which cell a spanning cell widens or narrows, and
// what a column edit may not write over. A row that starts or ends with empty grid columns (w:gridBefore, w:gridAfter)
// would need those widened too, which no writer does yet: a column edit there is refused.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, NewBlock, PartName } from "@agentic-office/types";
import { child, rowWidth, type Named } from "../wml/index.ts";
import { shownRows, type GridRow, type GridSlot, type TableTarget } from "./table-grid.ts";
import { pendingIn, shapesIn, spanOf, type Span } from "./table-guard.ts";
import { found, refuse, type Context, type Found } from "./targets.ts";

/** What a new column at grid column `at` does in one row: a cell before or after a neighbour, or a wider cell. */
export type ColumnSlot =
  | { readonly k: "after"; readonly cell: GridSlot }
  | { readonly k: "before"; readonly cell: GridSlot }
  | { readonly k: "widen"; readonly cell: GridSlot };

/** Where a new column whose first grid column is `at` goes in `row`. */
export function columnSlot(row: GridRow, at: number): ColumnSlot | null {
  const across = row.cells.find((s) => s.column < at && at < s.column + s.span);
  if (across !== undefined) return { k: "widen", cell: across };
  const before = row.cells.find((s) => s.column + s.span === at);
  if (before !== undefined) return { k: "after", cell: before };
  const after = row.cells.find((s) => s.column === at);
  if (after !== undefined) return { k: "before", cell: after };
  const last = row.cells.at(-1);
  return last === undefined ? null : { k: "after", cell: last };
}

const issue = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

/** One text per row the reader sees, from the top; "" where a spanning cell widens over the new column's place. */
export function columnTexts(
  t: TableTarget,
  at: number,
  cells: readonly string[],
  path: string,
): Found<string[]> {
  const shown = shownRows(t.grid);
  if (cells.length !== shown.length)
    return refuse(
      issue(path, `${cells.length} texts`, `${shown.length}, one per row from the top`),
    );
  for (const [k, row] of shown.entries()) {
    const slot = columnSlot(row, at);
    if (slot?.k === "widen" && (cells[k] ?? "") !== "")
      return refuse(
        issue(
          `${path}[${k}]`,
          `{${slot.cell.anchor ?? ""}} spans the new column's place in row ${k + 1}, so it widens and takes no new cell`,
          '""',
        ),
      );
  }
  return found([...cells]);
}

/**
 * Why a cell of new column `k` of an insertion at grid column `at` cannot go to the cell before it, or null: it has
 * words, no cell stands before it, or the one there is merged down its column.
 */
export function coveredProblem(
  t: TableTarget,
  at: number,
  k: number,
  b: Pick<NewBlock, "cells" | "covered">,
  path: string,
): RefusalReason | null {
  for (const [r, row] of shownRows(t.grid).entries()) {
    if (b.covered?.[r] !== true) continue;
    const slot = columnSlot(row, at);
    const free = k > 0 || (slot?.k === "after" && slot.cell.w.vmerge === null) || slot?.k === "widen";
    if ((b.cells?.[r] ?? "") !== "" || !free)
      return issue(
        `${path}.covered[${r}]`,
        "a cell that the one before it cannot cover",
        "an empty cell after another of its row that is not merged down its column",
      );
  }
  return null;
}

function partOf(c: Context, part: PartName): Named | null {
  return c.wdoc.stories.find((s) => s.part === part)?.named ?? null;
}

/** The grid columns a column edit touches: [from, to], from 1. */
export interface Columns {
  readonly from: number;
  readonly to: number;
}

/**
 * The refusal for a column edit over grid columns `cols` (an insertion's place is `{from: at, to: at - 1}`), or null:
 * empty grid columns at a row's ends, a revision shape or another author's pending change in the table's properties
 * or grid, a row's properties, a cell the edit adds beside, removes, widens or narrows, or a cell it gives a width.
 */
export function columnProblem(
  c: Context,
  t: TableTarget,
  cols: Columns,
  pending: (part: PartName, spans: readonly Span[], anchor: AnchorId) => RefusalReason | null = (
    part,
    spans,
    anchor,
  ) => pendingIn(c, part, spans, anchor),
): RefusalReason | null {
  const part = t.target.story.story.part;
  const n = partOf(c, part);
  if (n === null) return { code: "core_fault", guard: "post_write_check", id: "no part" };
  const tbl = t.grid.w.at;
  const spans: Span[] = [];
  for (const props of ["w:tblPr", "w:tblGrid"]) {
    const el = child(n, tbl, props);
    if (el >= 0) spans.push(spanOf(n, el));
  }
  for (const row of t.grid.rows) {
    const trPr = child(n, row.w.at, "w:trPr");
    if (trPr >= 0 && (child(n, trPr, "w:gridBefore") >= 0 || child(n, trPr, "w:gridAfter") >= 0))
      return { code: "unsupported_in_v1", capability: "table_structure", anchor: t.target.anchor };
    if (trPr >= 0) spans.push(spanOf(n, trPr));
    for (const cell of touched(row, cols)) spans.push(spanOf(n, cell.w.at));
    // A row of one fixed unit gives every cell a new width (table-widths.ts): a pending change of its properties.
    if (
      rowWidth(
        n,
        row.cells.map((s) => s.w.at),
      ) === null
    )
      continue;
    for (const cell of row.cells) {
      const change = child(n, child(n, cell.w.at, "w:tcPr"), "w:tcPrChange");
      if (change >= 0) spans.push(spanOf(n, change));
    }
  }
  const anchors = t.grid.rows.flatMap((r) =>
    touched(r, cols).flatMap((s) => (s.anchor === null ? [] : [s.anchor])),
  );
  return pending(part, spans, t.grid.anchor) ?? shapesIn(c, anchors);
}

/** The cells of a row a column edit over `cols` touches: those it covers, and its neighbours for an insertion. */
function touched(row: GridRow, cols: Columns): GridSlot[] {
  if (cols.to < cols.from) {
    const slot = columnSlot(row, cols.from);
    return slot === null ? [] : [slot.cell];
  }
  return row.cells.filter((s) => s.column <= cols.to && cols.from < s.column + s.span);
}
