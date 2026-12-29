// Table plans written with core/revisions/write's table writers, every change a tracked revision under the turn's
// stamp: rows and their cells' texts, a column's cells in each row with the grid and the other cells' widths and
// spans as property changes (table-widths.ts), and a new table. Each declares its new blocks in reading order, the
// blocks it deletes, and the tables, rows and cells it reshapes, for the anchors (core/anchors/inherit.ts) and the
// effect guard.
import type { AnchorId, BlockKind, MarkSpan, OpId } from "@agentic-office/types";
import { mintForOp } from "../anchors/mint.ts";
import {
  afterMoved,
  cellInsertion,
  endsContainer,
  newParagraphs,
  rowInsertion,
  savedProperties,
  tableInsertion,
  type CellLook,
  type PropertiesName,
  type PropertyWrite,
} from "../revisions/write/index.ts";
import type { MarkedPieces } from "../revisions/write/blocks.ts";
import { wAt } from "../revisions/write/xml.ts";
import type { StyleSheet } from "../styles/index.ts";
import { gridWidths, type Named, type WDoc } from "../wml/index.ts";
import { escapeAttribute, type XmlSplice } from "../xml/index.ts";
import { alignOf, columnAligns } from "./table-follow.ts";
import { placeSaid, type Place } from "./place.ts";
import { ownColumns, placedAfter, wideCells } from "./table-across.ts";
import { columnSlot, isCell } from "./table-column.ts";
import type { GridRow, TableTarget } from "./table-grid.ts";
import { leftOutProps, type LeftOut } from "./table-left-out.ts";
import { formatFor, runsOf } from "./marked.ts";
import { cellProps, downMarkup, gridMarkup, spanMarkup } from "./table-props.ts";
import type { TableFormatPlan } from "./table-format.ts";
import { widthsOf, type ColumnsPlan, type RowsPlan, type TablePlan } from "./table-insert.ts";
import type { TableMovePlan } from "./table-move.ts";
import { cellLooks, rowCellLook, wordsIn, wordsLike } from "./table-cells.ts";
import { newWidth, resized, sized, type Sized } from "./table-widths.ts";
import { smallest, withBreak } from "./held-break.ts";
import { markFor, partOf, type Writer } from "./writer.ts";

/** A new cell's text as the pieces the agent marked, each setting exactly its marks; none unmarked. */
export function piecesOf(text: string, spans: readonly MarkSpan[] | undefined): MarkedPieces | undefined {
  return runsOf(text, 0, spans, [])?.map((r) => ({
    text: r.text,
    format: r.marks === null ? null : formatFor(r.marks, {}),
  }));
}

/** Hands out the anchors one op's new blocks take, in order, so a replay mints them again. */
export function minter(w: Writer, op: OpId): () => AnchorId {
  let k = 0;
  return () => {
    const a = mintForOp(w.ctx.proposal, op, k++, w.issued);
    w.issued.add(a);
    return a;
  };
}

export function declare(
  w: Writer,
  op: OpId,
  anchor: AnchorId,
  kind: BlockKind,
  place: Place,
  text = "",
): void {
  w.effect.inserted.push({ op, anchor, afterAnchor: place.after, text, kind, ...placeSaid(place) });
}

/** A table whose grid is written: `was` with columns that its grid had left out is wider by those. */
export function reshapeGrid(w: Writer, n: Named, op: OpId, t: TableTarget, was: readonly number[]): void {
  if (gridWidths(n, t.grid.w.at).length < was.length) w.effect.reshaped.push({ op, anchor: t.grid.anchor, widths: true });
  else reshape(w, op, t.grid.anchor);
}

export const reshape = (w: Writer, op: OpId, anchor: AnchorId | null): void => {
  if (anchor !== null && !w.effect.reshaped.some((r) => r.anchor === anchor))
    w.effect.reshaped.push({ op, anchor });
};

/** A new row's cells and their paragraphs, declared under the row's anchor. */
function declareCells(
  w: Writer,
  op: OpId,
  mint: () => AnchorId,
  row: AnchorId,
  texts: readonly string[],
  covered: readonly boolean[] = [],
): void {
  for (const [k, text] of texts.entries()) {
    if (covered[k] === true) continue;
    const cell = mint();
    declare(w, op, cell, "cell", { after: null, into: row });
    declare(w, op, mint(), "paragraph", { after: null, into: cell }, text);
  }
}

function writeRows(w: Writer, wdoc: WDoc, plan: RowsPlan): void {
  const { n, splices } = partOf(w, wdoc, plan.part);
  const mint = minter(w, plan.op);
  const at = plan.t.row?.w.at ?? -1;
  for (const r of plan.rows) {
    const marked = r.texts.map((text, k) => piecesOf(text, r.marks?.[k]));
    const theirs = cellLooks(n, r.like.w.at, r.keep === true, r.body === true ? wdoc.sheet : null);
    const own = r.made === undefined ? theirs : r.made.flatMap((m) => theirs[m.like] ?? []);
    const looks = wordsLike(n, own, r, wdoc.sheet);
    const fills = r.body === true ? r.texts.map((_, k) => r.fills?.[k] ?? "none") : r.fills;
    const opts = {
      like: r.like.w.at,
      header: r.header,
      merges: r.merges,
      gone: r.gone,
      marked,
      looks,
      ...(fills === undefined ? {} : { fills }),
      ...(plan.copies === undefined ? {} : { copies: plan.copies }),
      ...(r.height === undefined ? {} : { height: r.height }),
    };
    const across =
      r.made === undefined
        ? {}
        : { from: r.made.map((m) => m.like), props: wideCells(n, r, fills, widthsOf(wdoc, plan.t)) };
    const s = rowInsertion(n, at, plan.where, r.texts, w.ids, w.ctx.stamp, { ...opts, ...across });
    if (s === null) throw new RangeError("a planned row does not fit its cells");
    splices.push(s);
    const row = mint();
    declare(w, plan.op, row, "row", plan.place);
    declareCells(w, plan.op, mint, row, r.texts);
  }
  reshape(w, plan.op, plan.t.grid.anchor);
}

/**
 * A table's, grid's, row's or cell's properties set to `next` (savedProperties): over a pending change of the
 * author's own, a direct save leaves it one with the table's and its other rows' and cells' (read/halves.ts).
 */
export function tableProperties(
  w: Writer,
  n: Named,
  el: number,
  props: PropertiesName,
  next: string,
): PropertyWrite {
  return savedProperties(w.ctx.mode === "direct", n, el, props, next, w.ids, w.ctx.stamp);
}

/** Each old cell's new width and span as a property change; `delta` widens a dxa cell of a row kept as it was. */
export function writeWidths(
  w: Writer,
  n: Named,
  splices: XmlSplice[],
  op: OpId,
  cells: readonly Sized[],
  delta: (s: Sized) => number,
): void {
  for (const s of cells) {
    const next = resized(n, s, delta(s));
    if (s.old === null || next === null) continue;
    const r = tableProperties(w, n, s.old.w.at, "w:tcPr", next);
    if (!r.ok) throw new RangeError(`a cell's properties: ${r.why}`);
    splices.push(r.splice);
    reshape(w, op, s.old.anchor);
  }
}

function writeColumns(w: Writer, n: Named, splices: XmlSplice[], plan: ColumnsPlan, wdoc: WDoc): void {
  const mint = minter(w, plan.op);
  const { sheet } = wdoc;
  const was = widthsOf(wdoc, plan.t);
  const added = plan.grid
    .slice(plan.at - 1, plan.at - 1 + plan.columns.length)
    .reduce((a, b) => a + b, 0);
  const rows = plan.t.grid.rows.filter((r) => r.anchor !== null);
  const aligns = columnAligns(
    rows.map((r) => r.cells.map((s) => ({ text: s.text, jc: alignOf(s.w) }))),
    rows[0]?.w.header === true,
    plan.columns,
  );
  let shown = 0;
  for (const row of plan.t.grid.rows) {
    const k = row.anchor === null ? -1 : shown++;
    // A struck row that ends before the column stays as it is, so that it can come back so.
    const slot = columnSlot(row, plan.at, k < 0 ? plan.at > endOf(row) : plan.leaves?.[k]);
    if (slot === null) continue;
    const own = ownColumns(plan, k);
    const cells = sized(n, row.cells, placedAfter(row, plan, slot, own), plan.grid, uneven(row, was.length) ? was : undefined);
    writeWidths(w, n, splices, plan.op, cells, () => added);
    const out = (side: "before" | "after"): number => (slot.k === "out" && slot.side === side ? plan.columns.length : 0);
    writeLeftOut(w, n, splices, plan.op, row, { before: row.skipped + out("before"), after: row.after + out("after") }, plan.grid);
    if (!isCell(slot) || slot.k === "widen" || own.length === 0) continue;
    const fresh = cells.filter((s) => s.old === null);
    const look = rowCellLook(n, row.cells);
    const x = wAt(n.t, slot.cell.w.at);
    // A new column aligns as the table's columns of its kind do, where it has one; else as its row agrees.
    const kind = (c: number): CellLook => {
      const jc = k < 0 ? undefined : aligns[c]?.[k];
      const like = plan.looks[c]?.cellsLike?.[k] ?? null;
      const theirs = like === null ? {} : wordsIn(n, row, slot.cell, like, sheet);
      if (jc === undefined) return { ...look, ...theirs };
      const markup = jc === null ? "" : `<${x.el("jc")} ${x.el("val")}="${escapeAttribute(jc)}"/>`;
      return { ...look, ...theirs, para: { spacing: look.para?.spacing ?? "", jc: markup } };
    };
    const where = slot.k === "after" ? "after" : "before";
    const prior = row.cells[row.cells.indexOf(slot.cell) - 1]?.anchor ?? null;
    let place: Place =
      slot.k === "after"
        ? { after: slot.cell.anchor, into: null }
        : prior === null
          ? { after: null, into: row.anchor }
          : { after: prior, into: null };
    for (const [i, { j: c, span }] of own.entries()) {
      const text = k < 0 ? "" : (plan.columns[c]?.[k] ?? "");
      const pieces = piecesOf(text, plan.marks?.[c]?.[k]);
      const size = fresh[i];
      const props = cellProps(
        n,
        slot.cell.w.at,
        `${size === undefined ? "" : newWidth(n, slot.cell.w.at, size)}${spanMarkup(n, slot.cell.w.at, span)}${downMarkup(n, slot.cell.w.at, plan.merges?.[c]?.[k] ?? null)}`,
        plan.looks[c]?.fills?.[k] ?? null,
      );
      const made = cellInsertion(
        n,
        slot.cell.w.at,
        where,
        text,
        w.ids,
        w.ctx.stamp,
        props,
        pieces,
        kind(c),
        plan.copies,
      );
      splices.push(made);
      if (row.anchor === null) continue;
      const cell = mint();
      declare(w, plan.op, cell, "cell", place);
      declare(w, plan.op, mint(), "paragraph", { after: null, into: cell }, text);
      place = { after: cell, into: null };
    }
    reshape(w, plan.op, row.anchor);
  }
  const grid = tableProperties(
    w,
    n,
    plan.t.grid.w.at,
    "w:tblGrid",
    gridMarkup(n, plan.t.grid.w.at, plan.grid),
  );
  if (!grid.ok) throw new RangeError(`the table's grid: ${grid.why}`);
  splices.push(grid.splice);
  reshapeGrid(w, n, plan.op, plan.t, was);
}

/** The column after a row's last cell. */
const endOf = ({ cells }: GridRow): number => (cells.at(-1)?.column ?? 1) + (cells.at(-1)?.span ?? 0);

/** Whether a row leaves columns of its table out, or ends before the last of its `columns`. */
export const uneven = (row: GridRow, columns: number): boolean => row.skipped > 0 || endOf(row) <= columns;

/** The columns a row leaves out before its first cell and after its last, once some went or came among them. */
export function writeLeftOut(w: Writer, n: Named, splices: XmlSplice[], op: OpId, row: GridRow, next: LeftOut, grid: readonly number[]): void {
  const props = leftOutProps(n, row, next, grid);
  if (props === null) return;
  const r = tableProperties(w, n, row.w.at, "w:trPr", props);
  if (!r.ok) throw new RangeError(`a row's properties: ${r.why}`);
  splices.push(r.splice);
  reshape(w, op, row.anchor);
}

const endsBody = (n: Named, p: number): boolean =>
  n.name[n.t.parent[p] ?? -1] === "w:body" && endsContainer(n, p);

/**
 * A table's markup put at its spot, with the paragraphs it asks for beside it and the section break it stands before
 * (table-spot.ts). `mint`: the operation's anchors; `table`: declares the table, at the place given, and hands back its
 * anchor. `tight`: rows each of an exact height, as a sheet of labels has, under which there can be no room for even the
 * smallest line.
 */
export function placeTable(
  w: Writer,
  n: Named,
  splices: XmlSplice[],
  plan: TablePlan | TableMovePlan,
  xml: string,
  tight: boolean,
  mint: () => AnchorId,
  table: (place: Place) => AnchorId,
): void {
  const { element: at, holds } = plan;
  const asked = (side: "before" | "after"): boolean => plan.apart === side || plan.apart === "both";
  const empty = (): string => newParagraphs(n, at, [null], [""], w.ids, w.ctx.stamp);
  const lead = plan.gap === "lead" || asked("before") ? empty() : "";
  const last = endsBody(n, at) ? smallest(wAt(n.t, at), tight) : plan.numbered === true ? null : at;
  const split =
    plan.gap === "split" && holds === undefined
      ? newParagraphs(n, at, [last], [""], w.ids, w.ctx.stamp, at)
      : plan.gap === "trail" || asked("after")
        ? empty()
        : "";
  if (plan.gap === "split") markFor(w, plan.part, at, "ins", plan.op);
  let place = plan.place;
  if (lead !== "") {
    const gap = mint();
    declare(w, plan.op, gap, "paragraph", place);
    place = { after: gap, into: null };
  }
  const anchor = table(place);
  const after = split === "" ? anchor : mint();
  if (split !== "") declare(w, plan.op, after, "paragraph", { after: anchor, into: null });
  const blocks = `${lead}${xml}${split}`;
  const text =
    holds === undefined
      ? blocks
      : withBreak(w, { n, splices }, { ...plan, holds }, [blocks], after, true);
  const to = plan.where === "before" ? (n.t.start[at] ?? 0) : afterMoved(n, at);
  splices.push({ from: to, to, text });
}

/** A new table, with the paragraph its gap asks for (table-look.ts newTablePlace) beside it. */
function writeTable(w: Writer, n: Named, splices: XmlSplice[], plan: TablePlan): void {
  const mint = minter(w, plan.op);
  const width = plan.rows[0]?.length ?? 0;
  const marked = plan.rows.map((texts, r) =>
    texts.map((text, k) => piecesOf(text, plan.marks?.[r * width + k])),
  );
  const covered = plan.rows.map((_, r) => (plan.covered ?? []).slice(r * width, (r + 1) * width));
  const s = tableInsertion(
    n,
    plan.element,
    plan.where,
    plan.rows,
    w.ids,
    w.ctx.stamp,
    plan.look,
    marked,
    plan.fills ?? [],
    plan.copies,
    covered,
    plan.merges,
  );
  const tight = plan.look.heights?.every((h) => h?.rule === "exact") === true;
  placeTable(w, n, splices, plan, s.text, tight, mint, (place) => {
    const table = mint();
    declare(w, plan.op, table, "table", place);
    for (const [r, texts] of plan.rows.entries()) {
      const row = mint();
      declare(w, plan.op, row, "row", { after: null, into: table });
      declareCells(w, plan.op, mint, row, texts, covered[r]);
    }
    return table;
  });
}

/**
 * A table format: one change of the table's, its grid's and each row's and cell's properties, and the table reshaped
 * for the effect guard.
 */
export function writeTableFormat(w: Writer, wdoc: WDoc, plan: TableFormatPlan): void {
  const part = partOf(w, wdoc, plan.part);
  const changes = [
    ...(plan.tblPr === null
      ? []
      : [{ el: plan.table, props: "w:tblPr" as const, xml: plan.tblPr }]),
    ...(plan.grid === null
      ? []
      : [{ el: plan.table, props: "w:tblGrid" as const, xml: plan.grid }]),
    ...plan.rows.map((r) => ({ el: r.row, props: "w:trPr" as const, xml: r.trPr })),
    ...plan.exceptions.map((r) => ({ el: r.row, props: "w:tblPrEx" as const, xml: r.tblPrEx })),
    ...plan.cells.map((c) => ({ el: c.cell, props: "w:tcPr" as const, xml: c.tcPr })),
  ];
  for (const ch of changes) {
    const r = tableProperties(w, part.n, ch.el, ch.props, ch.xml);
    if (!r.ok) throw new RangeError(`the ${ch.props} properties: ${r.why}`);
    part.splices.push(r.splice);
  }
  for (const a of [plan.anchor, ...plan.members]) reshape(w, plan.op, a);
  if (plan.grid !== null)
    w.effect.reshaped.push({ op: plan.op, anchor: plan.anchor, widths: true });
}

/** A row, column or table insertion: its splices in its part, and what it declares. */
export function writeTableInsert(
  w: Writer,
  wdoc: WDoc,
  plan: RowsPlan | ColumnsPlan | TablePlan,
): void {
  if (plan.k === "rows") {
    writeRows(w, wdoc, plan);
    return;
  }
  const part = partOf(w, wdoc, plan.part);
  if (plan.k === "columns") writeColumns(w, part.n, part.splices, plan, wdoc);
  else writeTable(w, part.n, part.splices, plan);
}
