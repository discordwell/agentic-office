// move_row: a row of a table moved beside the row of another cell of the same table, in the batch's order, its cells
// (their words, fills and all) as they are. A row holding cells merged across rows, or a place inside such cells, is
// refused as a merge.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, TableOp } from "@agentic-office/types";
import { wrongUnit } from "../target.ts";
import { unitAt } from "../units.ts";
import type { DeckWork } from "../work.ts";
import * as G from "./grid.ts";

type Move = Extract<TableOp, { op: "edit_table"; edit: "move_row" }>;

/** The grid a batch edits, with the table it is and the words its op adds to the answer. */
interface Moving {
  readonly grid: G.Grid;
  readonly anchor: AnchorId;
  readonly index: number;
  readonly changes: string[];
}

export const merged = (anchor: AnchorId): RefusalReason => ({
  code: "unsupported_in_v1",
  capability: "table_merge",
  anchor,
});

/**
 * A row moved beside the row of another cell of its table, its cells, fills and all, as they are; refused where it
 * holds cells merged across rows or would land inside such cells.
 */
export function rowMove(
  w: DeckWork,
  h: Moving,
  op: Move,
  r: number,
  index: number,
): RefusalReason | null {
  const g = h.grid;
  const found = unitAt(w.bound, op.to);
  if (!found.ok) return found.reason;
  const u = found.value;
  const table =
    u.kind === "cell"
      ? w.bound.anchorOf(u.slide.key, u.path.length > 1 ? "member" : "piece", u.path)
      : null;
  if (u.kind !== "cell" || table !== h.anchor)
    return wrongUnit(u, "a cell of the table the moved row is in", null);
  const at = G.placeOf(g, u.body.cell ?? [0, 0]);
  if (at === null) return { code: "batch_overlap", first: h.index, second: index, anchor: op.to };
  const [t] = at;
  const row = g.rows[r];
  if (row === undefined || t === r) return null;
  if (!G.rowGoes(g, r).ok) return merged(op.anchor);
  const rest = g.rows.filter((_, k) => k !== r);
  const to = (t > r ? t - 1 : t) + (op.where === "after" ? 1 : 0);
  if (!G.rowCut({ widths: g.widths, rows: rest }, to).ok) return merged(op.to);
  g.rows = [...rest.slice(0, to), row, ...rest.slice(to)];
  h.changes.push(`row ${r + 1} moved ${op.where} row ${t + 1} ("${row.cells[0]?.text ?? ""}")`);
  return null;
}
