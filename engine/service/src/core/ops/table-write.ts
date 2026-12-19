// Table plans written with core/revisions/write's table writers, every change a tracked revision under the turn's
// stamp: rows and their cells' texts, a column's cells in each row with the grid and the other cells' widths and
// spans as property changes (table-widths.ts), and a new table. Each declares its new blocks in reading order, the
// blocks it deletes, and the tables, rows and cells it reshapes, for the anchors (core/anchors/inherit.ts) and the
// effect guard.
import type { AnchorId, BlockKind, MarkSpan, OpId, RevisionKey } from "@agentic-office/types";
import { mintForOp } from "../anchors/mint.ts";
import {
  cellInsertion,
  changeProperties,
  newParagraphs,
  newPropertiesSplice,
  ownInserted,
  rowInsertion,
  sameProperties,
  tableInsertion,
  underOwnChange,
  type CellLook,
  type PropertiesName,
  type PropertyWrite,
} from "../revisions/write/index.ts";
import type { MarkedPieces } from "../revisions/write/blocks.ts";
import { wAt } from "../revisions/write/xml.ts";
import { children, type Named, type WDoc } from "../wml/index.ts";
import { elementRange, escapeAttribute, type XmlSplice } from "../xml/index.ts";
import { alignOf, columnAligns } from "./table-follow.ts";
import type { Place } from "./place.ts";
import { columnSlot, type ColumnSlot } from "./table-column.ts";
import { formatFor, runsOf } from "./marked.ts";
import type { GridRow } from "./table-grid.ts";
import { cellProps, gridMarkup } from "./table-props.ts";
import type { TableFormatPlan } from "./table-format.ts";
import type { ColumnsPlan, RowsPlan, TableInsertPlan, TablePlan } from "./table-insert.ts";
import { cellLooks, rowCellLook } from "./table-cells.ts";
import { newWidth, resized, sized, type Placed, type Sized } from "./table-widths.ts";
import { markFor, partOf, type Writer } from "./writer.ts";

/** A new cell's text as the pieces the agent marked, each setting exactly its marks; none unmarked. */
function piecesOf(text: string, spans: readonly MarkSpan[] | undefined): MarkedPieces | undefined {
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
  const firstIn = place.into === null ? {} : { firstIn: place.into };
  w.effect.inserted.push({ op, anchor, afterAnchor: place.after, text, kind, ...firstIn });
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
): void {
  for (const text of texts) {
    const cell = mint();
    declare(w, op, cell, "cell", { after: null, into: row });
    declare(w, op, mint(), "paragraph", { after: null, into: cell }, text);
  }
}

function writeRows(w: Writer, n: Named, splices: XmlSplice[], plan: RowsPlan): void {
  const mint = minter(w, plan.op);
  const at = plan.t.row?.w.at ?? -1;
  for (const r of plan.rows) {
    const marked = r.texts.map((text, k) => piecesOf(text, r.marks?.[k]));
    const looks = cellLooks(n, r.like.w.at, r.keep === true);
    const opts = {
      like: r.like.w.at,
      header: r.header,
      merges: r.merges,
      marked,
      looks,
      ...(r.fills === undefined ? {} : { fills: r.fills }),
      ...(plan.copies === undefined ? {} : { copies: plan.copies }),
      ...(r.height === undefined ? {} : { height: r.height }),
    };
    const s = rowInsertion(n, at, plan.where, r.texts, w.ids, w.ctx.stamp, opts);
    if (s === null) throw new RangeError("a planned row does not fit its cells");
    splices.push(s);
    const row = mint();
    declare(w, plan.op, row, "row", plan.place);
    declareCells(w, plan.op, mint, row, r.texts);
  }
  reshape(w, plan.op, plan.t.grid.anchor);
}

/** Row `row` after a column insertion: its old cells, the spanning one wider, and the new cells in their place. */
function placedAfter(row: GridRow, plan: ColumnsPlan, slot: ColumnSlot): Placed[] {
  const count = plan.columns.length;
  const old = row.cells.map((s): Placed => {
    if (slot.k === "widen" && s === slot.cell)
      return { old: s, first: s.column, span: s.span + count };
    return { old: s, first: s.column >= plan.at ? s.column + count : s.column, span: s.span };
  });
  if (slot.k === "widen") return old;
  const fresh = plan.columns.map((_, j): Placed => ({ old: null, first: plan.at + j, span: 1 }));
  return [...old, ...fresh].sort((a, b) => a.first - b.first);
}

/**
 * A table's, grid's, row's or cell's properties set to `next`, as changeProperties writes them. A direct save accepts
 * what it writes, so over a pending change of the author's own it writes the properties under that change as it is:
 * the change is one with the table's and its other rows' and cells' (read/halves.ts), for a person to decide whole,
 * and rejecting it gives the table as it was before it.
 */
export function tableProperties(
  w: Writer,
  n: Named,
  el: number,
  props: PropertiesName,
  next: string,
): PropertyWrite {
  const kept = w.ctx.mode === "direct" ? underOwnChange(n, el, props, next, w.ctx.stamp) : null;
  return kept === null
    ? changeProperties(n, el, props, next, w.ids, w.ctx.stamp)
    : { ok: true, splice: kept };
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

function writeColumns(w: Writer, n: Named, splices: XmlSplice[], plan: ColumnsPlan): void {
  const mint = minter(w, plan.op);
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
    const slot = columnSlot(row, plan.at);
    if (slot === null) continue;
    const cells = sized(n, row.cells, placedAfter(row, plan, slot), plan.grid);
    writeWidths(w, n, splices, plan.op, cells, () => added);
    if (slot.k === "widen") continue;
    const fresh = cells.filter((s) => s.old === null);
    const look = rowCellLook(n, row.cells);
    const x = wAt(n.t, slot.cell.w.at);
    // A new column aligns as the table's columns of its kind do, where it has one; else as its row agrees.
    const kind = (c: number): CellLook => {
      const jc = k < 0 ? undefined : aligns[c]?.[k];
      if (jc === undefined) return look;
      const markup = jc === null ? "" : `<${x.el("jc")} ${x.el("val")}="${escapeAttribute(jc)}"/>`;
      return { ...look, para: { spacing: look.para?.spacing ?? "", jc: markup } };
    };
    const where = slot.k === "after" ? "after" : "before";
    const prior = row.cells[row.cells.indexOf(slot.cell) - 1]?.anchor ?? null;
    let place: Place =
      slot.k === "after"
        ? { after: slot.cell.anchor, into: null }
        : prior === null
          ? { after: null, into: row.anchor }
          : { after: prior, into: null };
    for (const [c, column] of plan.columns.entries()) {
      const text = k < 0 ? "" : (column[k] ?? "");
      const pieces = piecesOf(text, plan.marks?.[c]?.[k]);
      const size = fresh[c];
      const props = cellProps(
        n,
        slot.cell.w.at,
        size === undefined ? "" : newWidth(n, slot.cell.w.at, size),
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
  reshape(w, plan.op, plan.t.grid.anchor);
}

/** A new table, with the paragraph its gap asks for (table-look.ts newTablePlace) beside it. */
function writeTable(w: Writer, n: Named, splices: XmlSplice[], plan: TablePlan): void {
  const mint = minter(w, plan.op);
  const width = plan.rows[0]?.length ?? 0;
  const marked = plan.rows.map((texts, r) =>
    texts.map((text, k) => piecesOf(text, plan.marks?.[r * width + k])),
  );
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
  );
  const at = plan.element;
  const asked = (side: "before" | "after"): boolean => plan.apart === side || plan.apart === "both";
  const empty = (): string => newParagraphs(n, at, [null], [""], w.ids, w.ctx.stamp);
  const lead = plan.gap === "lead" || asked("before") ? empty() : "";
  const split =
    plan.gap === "split"
      ? newParagraphs(n, at, [at], [""], w.ids, w.ctx.stamp, at)
      : plan.gap === "trail" || asked("after")
        ? empty()
        : "";
  if (plan.gap === "split") markFor(w, plan.part, at, "ins", plan.op);
  splices.push({ ...s, text: `${lead}${s.text}${split}` });
  let place = plan.place;
  if (lead !== "") {
    const gap = mint();
    declare(w, plan.op, gap, "paragraph", place);
    place = { after: gap, into: null };
  }
  const table = mint();
  declare(w, plan.op, table, "table", place);
  for (const texts of plan.rows) {
    const row = mint();
    declare(w, plan.op, row, "row", { after: null, into: table });
    declareCells(w, plan.op, mint, row, texts);
  }
  if (split !== "") declare(w, plan.op, mint(), "paragraph", { after: table, into: null });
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

const WRAPPERS: ReadonlySet<string> = new Set(["w:sdt", "w:sdtContent", "w:customXml"]);

/** The elements named `name` among `el`'s children, through content controls and custom XML, as wml/blocks.ts reads. */
function own(n: Named, el: number, name: string): number[] {
  return children(n, el).flatMap((c) =>
    n.name[c] === name ? [c] : WRAPPERS.has(n.name[c] ?? "") ? own(n, c, name) : [],
  );
}

/**
 * Whether a splice of the batch writes element `el`'s properties `props`: over or inside them, or, where it has none,
 * at the place they go (an insertion of the same element there) or over that place.
 */
function written(
  n: Named,
  splices: readonly XmlSplice[],
  el: number,
  props: PropertiesName,
): boolean {
  const at = children(n, el).find((c) => n.name[c] === props);
  if (at === undefined) {
    const p = newPropertiesSplice(n, el, props).from;
    return splices.some((s) => (s.from < p && p < s.to) || (s.from === p && s.to === p));
  }
  const { from, to } = elementRange(n.t, at);
  return splices.some((s) => s.from < to && from < s.to);
}

/**
 * Word writes a tracked change of a table's own properties in its w:tblPr and as a change of every row's and cell's
 * properties to the same ones, under one stamp, and counts and decides that as one change; a w:tblPrChange alone it
 * counts as none, and rejecting all leaves the table as changed. So a tracked table format that changes the w:tblPr
 * writes the change in each row and cell of the table (not of a table in a cell), after the batch's other writes: a
 * row or cell one of them writes (a row's own height, a column's widths) keeps that write, one the author inserted
 * needs none, and one with another author's pending change keeps theirs.
 */
export function writeTableRowsChange(
  w: Writer,
  wdoc: WDoc,
  plan: TableFormatPlan,
  perOp: Map<OpId, RevisionKey[]>,
): void {
  if (plan.tblPr === null || w.ctx.mode !== "tracked") return;
  const part = partOf(w, wdoc, plan.part);
  const n = part.n;
  const before = w.ids.keys.length;
  const change = (el: number, props: PropertiesName): void => {
    if (ownInserted(n, el, w.ctx.stamp) || written(n, part.splices, el, props)) return;
    const r = sameProperties(n, el, props, w.ids, w.ctx.stamp);
    if (r.ok) part.splices.push(r.splice);
  };
  for (const tr of own(n, plan.table, "w:tr")) {
    change(tr, "w:trPr");
    for (const tc of own(n, tr, "w:tc")) change(tc, "w:tcPr");
  }
  perOp.set(plan.op, [...(perOp.get(plan.op) ?? []), ...w.ids.keys.slice(before)]);
}

/** A row, column or table insertion: its splices in its part, and what it declares. */
export function writeTableInsert(w: Writer, wdoc: WDoc, plan: TableInsertPlan): void {
  const part = partOf(w, wdoc, plan.part);
  if (plan.k === "rows") writeRows(w, part.n, part.splices, plan);
  else if (plan.k === "columns") writeColumns(w, part.n, part.splices, plan);
  else writeTable(w, part.n, part.splices, plan);
}
