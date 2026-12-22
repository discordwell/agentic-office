// Cells joined into the rectangles a person would name them by: the runs down each column, then the columns beside one
// another whose runs are on the same rows.
import type { Area } from "@agentic-office/types";

/** The cells as areas, by row and then column. Each column's cells come in row order. */
export function areasOf(cells: Iterable<{ readonly row: number; readonly col: number }>): Area[] {
  const runs = new Map<number, [number, number][]>();
  for (const { row, col } of cells) {
    const mine = runs.get(col) ?? [];
    const last = mine.at(-1);
    if (last !== undefined && last[1] + 1 === row) last[1] = row;
    else mine.push([row, row]);
    runs.set(col, mine);
  }
  const joined: { top: number; bottom: number; left: number; right: number }[] = [];
  for (const col of [...runs.keys()].toSorted((a, b) => a - b))
    for (const [top, bottom] of runs.get(col) ?? []) {
      const beside = joined.find((a) => a.top === top && a.bottom === bottom && a.right + 1 === col);
      if (beside === undefined) joined.push({ top, bottom, left: col, right: col });
      else beside.right = col;
    }
  return joined.toSorted((a, b) => a.top - b.top || a.left - b.left);
}
