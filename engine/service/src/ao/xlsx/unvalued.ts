// The formula cells a workbook holds no stored value for, as areas: a viewer that does not recalculate shows each
// of them empty, so a save's receipt names every one it left so.
import type { WorkbookModel } from "../../core/sml/index.ts";
import { formatA1 } from "@agentic-office/types";

export interface Unvalued {
  readonly count: number;
  /** "Items!J413:S1641", in sheet order, then by row and column. */
  readonly areas: readonly string[];
}

export function unvalued(model: WorkbookModel): Unvalued {
  const areas: string[] = [];
  let count = 0;
  for (const s of model.sheets) {
    if (s.kind !== "worksheet") continue;
    const runs = new Map<number, [number, number][]>();
    for (const row of s.cells.rowNumbers())
      for (const c of s.cells.row(row)) {
        if (c.formula === null || c.cached !== null) continue;
        count++;
        const col = runs.get(c.at.col) ?? [];
        const last = col.at(-1);
        if (last !== undefined && last[1] + 1 === row) last[1] = row;
        else col.push([row, row]);
        runs.set(c.at.col, col);
      }
    const joined: { top: number; bottom: number; left: number; right: number }[] = [];
    for (const col of [...runs.keys()].toSorted((a, b) => a - b))
      for (const [top, bottom] of runs.get(col) ?? []) {
        const beside = joined.find(
          (a) => a.top === top && a.bottom === bottom && a.right + 1 === col,
        );
        if (beside === undefined) joined.push({ top, bottom, left: col, right: col });
        else beside.right = col;
      }
    const ordered = joined.toSorted((a, b) => a.top - b.top || a.left - b.left);
    for (const a of ordered) areas.push(formatA1(a, s.name));
  }
  return { count, areas };
}
