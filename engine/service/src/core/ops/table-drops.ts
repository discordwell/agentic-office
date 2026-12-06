// Table deletions written: each row marked deleted with its text, or removed when this turn inserted it, so no row
// carries two marks (inference); a vertical merge that starts in a deleted row restarts in the next row that stays, by
// w:cellMerge; and a column's cells deleted the same way, a spanning cell narrowed, the row's other cells given its
// width (table-widths.ts) and the grid changed. A tracked draft still shows a deleted column's cells, each with its
// pending deletion, so the direct draft that accepts them declares them deleted apart (Writer.directDeleted).
import type { AnchorId, OpId } from "@agentic-office/types";
import {
  cellDeletion,
  cellMerge,
  changeProperties,
  rowDeletion,
} from "../revisions/write/index.ts";
import type { Named, WCell, WDoc } from "../wml/index.ts";
import { elementRange, type XmlSplice } from "../xml/index.ts";
import type { GridRow, GridSlot, TableTarget } from "./table-grid.ts";
import { rowExpectText, under } from "./table-grid.ts";
import type { TableDrop } from "./table-delete.ts";
import { widthsOf } from "./table-insert.ts";
import { gridMarkup } from "./table-props.ts";
import { gridWithout, sized, type Placed, type Sized } from "./table-widths.ts";
import { reshape, writeWidths } from "./table-write.ts";
import { ownBy } from "./targets.ts";
import { partOf, type Writer } from "./writer.ts";

const removed = (n: Named, el: number): XmlSplice => ({ ...elementRange(n.t, el), text: "" });

/**
 * A block a deletion takes from the view, with the text it showed: a row or a table its cells' texts, as its `expect`
 * reads them, which the receipt states; `direct`: only once the deletion is accepted.
 */
function declareGone(
  w: Writer,
  t: TableTarget,
  op: OpId,
  anchor: AnchorId | null | undefined,
  direct = false,
  cells = "",
): void {
  if (anchor === null || anchor === undefined) return;
  const story = t.target.story;
  const body = story.story.blocks[story.anchors.indexOf(anchor)]?.body;
  const gone = { op, anchor, text: body?.k === "text" ? body.text : cells };
  (direct ? w.directDeleted : w.effect.deleted).push(gone);
}

/** The vertical merges that start in a deleted row and continue below it restart in the first row that stays. */
function restarts(
  w: Writer,
  n: Named,
  splices: XmlSplice[],
  t: TableTarget,
  gone: readonly GridRow[],
  op: OpId,
): void {
  const done = new Set<WCell>();
  const stays = (r: GridRow): boolean =>
    !gone.includes(r) &&
    !(r.w.mark !== null && (r.w.mark.kind === "del" || r.w.mark.kind === "moveFrom"));
  for (const row of gone) {
    const next = t.grid.rows.slice(t.grid.rows.indexOf(row) + 1).find(stays);
    if (next === undefined) continue;
    for (const s of row.cells) {
      if (s.w.vmerge !== "restart") continue;
      const below = next.cells.find((x: GridSlot) => x.column === s.column && x.span === s.span);
      if (below === undefined || below.w.vmerge !== "continue" || done.has(below.w)) continue;
      done.add(below.w);
      splices.push(cellMerge(n, below.w.at, "restart", w.ids, w.ctx.stamp));
      reshape(w, op, below.anchor);
    }
  }
}

function writeRowDrop(
  w: Writer,
  n: Named,
  splices: XmlSplice[],
  d: Extract<TableDrop, { k: "rows" }>,
  op: OpId,
): void {
  const own = ownBy(w.ctx.stamp);
  const mine = (r: GridRow): boolean => r.w.mark?.kind === "ins" && own(r.w.mark);
  // A table this turn inserted, every row of it going, goes whole: a table holds at least one row.
  if (d.whole && d.t.grid.rows.every(mine)) splices.push(removed(n, d.t.grid.w.at));
  else
    for (const r of d.rows)
      splices.push(
        ...(mine(r) ? [removed(n, r.w.at)] : rowDeletion(n, r.w.at, w.ids, w.ctx.stamp)),
      );
  if (d.whole) declareGone(w, d.t, op, d.t.grid.anchor, false, d.text);
  else {
    for (const r of d.rows) declareGone(w, d.t, op, r.anchor, false, rowExpectText(r));
    restarts(w, n, splices, d.t, d.rows, op);
    reshape(w, op, d.t.grid.anchor);
  }
}

/** Row `row`'s cells that a deletion of grid columns `from` to `to` keeps, each by its first grid column and span. */
function placedWithout(row: GridRow, from: number, to: number): Placed[] {
  const gone = to - from + 1;
  return row.cells.flatMap((s): Placed[] => {
    const last = s.column + s.span - 1;
    if (from <= s.column && last <= to) return [];
    const overlap = Math.max(0, Math.min(last, to) - Math.max(s.column, from) + 1);
    const first = s.column < from ? s.column : s.column > to ? s.column - gone : from;
    return [{ old: s, first, span: s.span - overlap }];
  });
}

function writeColumnDrop(
  wdoc: WDoc,
  w: Writer,
  n: Named,
  splices: XmlSplice[],
  d: Extract<TableDrop, { k: "columns" }>,
  op: OpId,
): void {
  const own = ownBy(w.ctx.stamp);
  const { from, to } = d.cols;
  const story = d.t.target.story;
  const widths = widthsOf(wdoc, d.t);
  const next = gridWithout(widths, from, to);
  for (const row of d.t.grid.rows) {
    for (const s of row.cells) {
      const last = s.column + s.span - 1;
      if (s.column < from || last > to) continue;
      const mine = s.w.mark?.kind === "ins" && own(s.w.mark);
      splices.push(...(mine ? [removed(n, s.w.at)] : cellDeletion(n, s.w.at, w.ids, w.ctx.stamp)));
      if (s.anchor === null) continue;
      if (mine) {
        declareGone(w, d.t, op, s.anchor);
        continue;
      }
      const at = story.anchors.indexOf(s.anchor);
      // The cell stays shown with its pending deletion; only its paragraphs leave the view.
      for (const i of under(story, at))
        if (story.story.blocks[i]?.body.k === "text") declareGone(w, d.t, op, story.anchors[i]);
      declareGone(w, d.t, op, s.anchor, true);
    }
    const lost = (s: Sized): number => {
      const column = s.old?.column ?? 0;
      const last = column + (s.old?.span ?? 0) - 1;
      return -widths
        .slice(Math.max(column, from) - 1, Math.min(last, to))
        .reduce((a, b) => a + b, 0);
    };
    writeWidths(w, n, splices, op, sized(n, row.cells, placedWithout(row, from, to), next), lost);
    reshape(w, op, row.anchor);
  }
  const grid = changeProperties(
    n,
    d.t.grid.w.at,
    "w:tblGrid",
    gridMarkup(n, d.t.grid.w.at, next),
    w.ids,
    w.ctx.stamp,
  );
  if (!grid.ok) throw new RangeError(`the table's grid: ${grid.why}`);
  splices.push(grid.splice);
  reshape(w, op, d.t.grid.anchor);
}

/** The table drops of one delete op. */
export function writeTableDrops(
  w: Writer,
  wdoc: WDoc,
  drops: readonly TableDrop[],
  op: OpId,
): void {
  for (const d of drops) {
    const part = partOf(w, wdoc, d.t.target.story.story.part);
    if (d.k === "rows") writeRowDrop(w, part.n, part.splices, d, op);
    else writeColumnDrop(wdoc, w, part.n, part.splices, d, op);
  }
}
