// Two operations of one batch on one table. A deleted row, table or column takes every block under it, so another
// operation on any of them overlaps it (plan.ts). A column edit rewrites the grid and every row, so it shares its
// table with no other row or column edit of the batch; rows inserted or deleted elsewhere in it may.
import type { AnchorId } from "@agentic-office/types";
import type { RefusalReason } from "@agentic-office/contracts";
import type { DeletePlan } from "./delete.ts";
import type { Plan } from "./plan.ts";
import { under } from "./table-grid.ts";
import type { TableDrop } from "./table-delete.ts";

/** The anchor of each block a table drop takes, as whole-block touches. */
function dropped(d: TableDrop): AnchorId[] {
  const story = d.t.target.story;
  const tree = (anchor: AnchorId | null): AnchorId[] => {
    if (anchor === null) return [];
    const at = story.anchors.indexOf(anchor);
    return [anchor, ...under(story, at).flatMap((i) => story.anchors[i] ?? [])];
  };
  if (d.k === "rows")
    return d.whole ? tree(d.t.grid.anchor) : d.rows.flatMap((r) => tree(r.anchor));
  return d.t.grid.rows.flatMap((r) =>
    r.cells
      .filter((s) => d.cols.from <= s.column && s.column + s.span - 1 <= d.cols.to)
      .flatMap((s) => tree(s.anchor)),
  );
}

export function tableTouches(p: DeletePlan): { anchor: AnchorId; regions: null }[] {
  return (p.tables ?? []).flatMap((d) => dropped(d).map((anchor) => ({ anchor, regions: null })));
}

/** Each table's structure edits in the batch: the plan's index, and whether it is a column edit. */
function edits(plans: readonly Plan[]): Map<AnchorId, { index: number; column: boolean }[]> {
  const out = new Map<AnchorId, { index: number; column: boolean }[]>();
  const add = (table: AnchorId, index: number, column: boolean): void => {
    out.set(table, [...(out.get(table) ?? []), { index, column }]);
  };
  for (const p of plans) {
    if (p.k === "rows" || p.k === "columns") add(p.t.grid.anchor, p.index, p.k === "columns");
    if (p.k === "delete")
      for (const d of p.tables ?? []) add(d.t.grid.anchor, p.index, d.k === "columns");
  }
  return out;
}

/** The first column edit that shares its table with another row or column edit of the batch. */
export function tableClash(plans: readonly Plan[]): RefusalReason | null {
  for (const [anchor, list] of edits(plans)) {
    if (list.length < 2 || !list.some((e) => e.column)) continue;
    const [first, second] = [list[0], list[1]];
    if (first !== undefined && second !== undefined)
      return { code: "batch_overlap", first: first.index, second: second.index, anchor };
  }
  return null;
}
