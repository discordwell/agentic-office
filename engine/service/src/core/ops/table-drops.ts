// Table deletions written: each row marked deleted with its text, or removed when this turn inserted it, so no row
// carries two marks (inference); a vertical merge that starts in a deleted row restarts in the next row that stays, by
// w:cellMerge; and a column's cells deleted the same way, a spanning cell narrowed, the row's other cells given its
// width (table-widths.ts) and the grid changed. A tracked draft still shows a deleted column's cells, each with its
// pending deletion, so the direct draft that accepts them declares them deleted apart (Writer.directDeleted).
import type { AnchorId, OpId } from "@agentic-office/types";
import { cellDeletion, cellMerge, rowDeletion, tagsRound, withControl } from "../revisions/write/index.ts";
import { markRevision, wAt } from "../revisions/write/xml.ts";
import { children, type Named, type WCell, type WDoc } from "../wml/index.ts";
import { elementRange, type XmlSplice } from "../xml/index.ts";
import type { GridRow, GridSlot, TableTarget } from "./table-grid.ts";
import { rowExpectText, under } from "./table-grid.ts";
import type { TableDrop } from "./table-delete.ts";
import { widthsOf } from "./table-insert.ts";
import { gridMarkup } from "./table-props.ts";
import { gridWithout, sized, type Placed, type Sized } from "./table-widths.ts";
import { minter, reshape, reshapeGrid, tableProperties, uneven, writeLeftOut, writeWidths } from "./table-write.ts";
import { ownBy } from "./targets.ts";
import { partOf, type Writer } from "./writer.ts";

/** A row or a cell taken out with the control round it alone, and the marks that this is new. */
function removed(n: Named, el: number): XmlSplice[] {
  const round = withControl(n, el, "both");
  return [round, ...(round === el ? [] : tagsRound(n, round))].map((x) => ({ ...elementRange(n.t, x), text: "" }));
}

/**
 * An empty paragraph after a table that ends the body, which nothing but the section's properties follows: once the
 * table goes the body still ends with a paragraph, as Word's body does (ECMA-376 Part 1, 17.2.2); none elsewhere. Its
 * mark is an insertion, so the tracked draft shows it new and the direct draft, accepting it, plain.
 */
export function lastParagraph(
  w: Writer,
  n: Named,
  tbl: number,
  anchor: AnchorId,
  op: OpId,
): XmlSplice[] {
  if (n.name[n.t.parent[tbl] ?? -1] !== "w:body") return [];
  const after = children(n, n.t.parent[tbl] ?? -1).filter((c) => c > tbl);
  if (after.some((c) => n.name[c] !== "w:sectPr")) return [];
  w.effect.inserted.push({ op, anchor: minter(w, op)(), afterAnchor: anchor, text: "" });
  const at = elementRange(n.t, tbl).to;
  const x = wAt(n.t, tbl);
  const ins = markRevision(x, "ins", w.ids, w.ctx.stamp);
  const mark = `<${x.el("pPr")}><${x.el("rPr")}>${ins}</${x.el("rPr")}></${x.el("pPr")}>`;
  return [{ from: at, to: at, text: `<${x.el("p")}>${mark}</${x.el("p")}>` }];
}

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

/** One cell of a row that stays, deleted with its words, or removed when this turn inserted it, and declared gone. */
export function dropCell(
  w: Writer,
  n: Named,
  splices: XmlSplice[],
  t: TableTarget,
  s: GridSlot,
  op: OpId,
): void {
  const mine = s.w.mark?.kind === "ins" && ownBy(w.ctx.stamp)(s.w.mark);
  splices.push(...(mine ? removed(n, s.w.at) : cellDeletion(n, s.w.at, w.ids, w.ctx.stamp)));
  if (s.anchor === null) return;
  if (mine) {
    declareGone(w, t, op, s.anchor);
    return;
  }
  const story = t.target.story;
  // The cell stays shown with its pending deletion; only its paragraphs leave the view.
  for (const i of under(story, story.anchors.indexOf(s.anchor)))
    if (story.story.blocks[i]?.body.k === "text") declareGone(w, t, op, story.anchors[i]);
  declareGone(w, t, op, s.anchor, true);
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
  const table = d.t.grid.anchor;
  if (d.whole) splices.push(...lastParagraph(w, n, d.t.grid.w.at, table, op));
  // A table this turn inserted, every row of it going, goes whole: a table holds at least one row.
  if (d.whole && d.t.grid.rows.every(mine)) splices.push(...removed(n, d.t.grid.w.at));
  else
    for (const r of d.rows)
      splices.push(
        ...(mine(r) ? removed(n, r.w.at) : rowDeletion(n, r.w.at, w.ids, w.ctx.stamp)),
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
  const { from, to } = d.cols;
  const widths = widthsOf(wdoc, d.t);
  const next = gridWithout(widths, from, to);
  for (const row of d.t.grid.rows) {
    for (const s of row.cells) {
      const last = s.column + s.span - 1;
      if (s.column < from || last > to) continue;
      dropCell(w, n, splices, d.t, s, op);
    }
    const lost = (s: Sized): number => {
      const column = s.old?.column ?? 0;
      const last = column + (s.old?.span ?? 0) - 1;
      return -widths
        .slice(Math.max(column, from) - 1, Math.min(last, to))
        .reduce((a, b) => a + b, 0);
    };
    writeWidths(w, n, splices, op, sized(n, row.cells, placedWithout(row, from, to), next, uneven(row, widths.length) ? widths : undefined), lost);
    const end = (row.cells.at(-1)?.column ?? 1) + (row.cells.at(-1)?.span ?? 0);
    const gone = (first: number, last: number): number => Math.max(0, Math.min(last, to) - Math.max(first, from) + 1);
    const left = { before: row.skipped - gone(1, row.skipped), after: row.after - gone(end, end + row.after - 1) };
    writeLeftOut(w, n, splices, op, row, left, next);
    reshape(w, op, row.anchor);
  }
  const grid = tableProperties(
    w,
    n,
    d.t.grid.w.at,
    "w:tblGrid",
    gridMarkup(n, d.t.grid.w.at, next),
  );
  if (!grid.ok) throw new RangeError(`the table's grid: ${grid.why}`);
  splices.push(grid.splice);
  reshapeGrid(w, n, op, d.t, widths);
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
