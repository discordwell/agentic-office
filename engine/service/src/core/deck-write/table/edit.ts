// edit_table: rows and columns added beside, or deleted at, the row or column of a cell the batch names, `expect` being
// that cell's text. Every op on one table edits one grid (grid.ts) in the batch's order, so "delete rows 3 and 5" is
// one call; finishTables then writes each grid back into its frame once, its rows measured again so none is shorter
// than its text, and declares the table at its new box and its new cells. A column added or deleted, or a size_columns
// op, sizes the columns again by their text (fit.ts); a size_rows op then gives the rows the height it asks (rows.ts).
import type { RefusalReason } from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import type { AnchorId, Emu, OpId, TableLines, TableOp } from "@agentic-office/types";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import type { PieceModel, SlideModel } from "../../pml/index.ts";
import type { Drawn } from "../../pieces/columns.ts";
import { A } from "../../pml/xml.ts";
import { plainText } from "../../pieces/text.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { mismatch, pieceExpectOk, pieceLabels } from "../expect.ts";
import { wrongUnit } from "../target.ts";
import { unitAt, type Unit } from "../units.ts";
import type { DeckWork } from "../work.ts";
import * as G from "./grid.ts";
import { merged, rowMove } from "./move.ts";
import { cellColoured } from "./recolour.ts";
import { newCells } from "./new-cells.ts";
import { declareRestyled } from "./restyled.ts";
import { asDrawn, asPut, gridSized, type Fit, type Sized } from "./fit.ts";
import { followsEdit } from "./follow.ts";
import { gridOf, type Holder } from "./grid-read.ts";
import { headerInPlace } from "./header-place.ts";
import { drawnWith, rowHeights } from "./measure.ts";
import { footerTop, sharedRows } from "./rows.ts";
import { counted, only } from "./refusals.ts";
import { ruled } from "./lines.ts";
import { extentOf, frameOf } from "./rewrite.ts";
import { cellsMade, tableTold } from "./said.ts";
import { cellSizes, sizeText, type CellSizes } from "./sizes.ts";

type Edit = Extract<TableOp, { op: "edit_table" }>;
type Size = Extract<Edit, { edit: "size_columns" | "size_rows" | "mark_header" | "size_text" | "rule_cells" }>;
type Cell = Extract<Unit, { kind: "cell" }>;

interface Held {
  readonly grid: G.Grid;
  /** Its rows as the batch read them, before any op of it. */
  readonly read: readonly G.GridRow[];
  readonly slide: SlideModel;
  readonly piece: PieceModel;
  readonly path: readonly number[];
  readonly anchor: AnchorId;
  readonly t: XmlTokens;
  readonly a: string;
  readonly op: OpId;
  readonly index: number;
  readonly changes: string[];
  /** Its columns sized again: asked, or after a column was added or deleted; null: they keep their shares. */
  fit: Fit | null;
  /** Its first row marked as the header row, or unmarked; null: as it is. */
  header: boolean | null;
  /** The size its cells' text takes, its rows then as tall as that text; null: as it is. */
  sizes: CellSizes | null;
  /** The lines its cells take, and the op that asks them; null: as they are. */
  lines: { readonly as: TableLines | "none" | null; readonly index: number } | null;
  /** The height its rows share, and the op that asks it; null: the rows' own. */
  height: { readonly emu: Emu; readonly index: number } | null;
}
const IN = 914_400;
const inches = (e: number): string => (e / IN).toFixed(2);
const HELD = new WeakMap<DeckWork, Map<AnchorId, Held>>();

const fold = (s: string): string => foldMap(s).folded.replace(/\s+/gu, " ").trim().toLowerCase();
const cellText = (u: Cell): string => u.body.body.paragraphs.map(plainText).join(" ");

function heldOf(w: DeckWork, u: Holder, index: number, id: OpId): Held | RefusalReason {
  const anchor = w.bound.anchorOf(u.slide.key, u.path.length > 1 ? "member" : "piece", u.path);
  if (anchor === null) return { code: "core_fault", guard: "post_write_check", id: "table anchor" };
  const map = HELD.get(w) ?? new Map<AnchorId, Held>();
  HELD.set(w, map);
  const had = map.get(anchor);
  if (had !== undefined) return had;
  if (u.piece.alternate)
    return { code: "read_only_piece", anchor, why: "alternate_content", capability: null };
  const t = w.plan.tokens(u.slide.part);
  const a = prefixFor(t, A);
  if (a === null)
    return { code: "core_fault", guard: "post_write_check", id: `prefixes of ${u.slide.part}` };
  const grid = gridOf(w, u, t, `${a}:`);
  const held: Held = {
    grid,
    read: [...grid.rows],
    slide: u.slide,
    piece: u.piece,
    path: u.path,
    anchor,
    t,
    a: `${a}:`,
    op: id,
    index,
    changes: [],
    fit: null,
    header: null,
    sizes: null,
    lines: null,
    height: null,
  };
  map.set(anchor, held);
  return held;
}

function rowEdit(
  w: DeckWork,
  h: Held,
  op: Edit,
  at: [number, number],
  index: number,
): RefusalReason | null {
  const g = h.grid;
  const [r] = at;
  const quote = g.rows[r]?.cells[0]?.text ?? "";
  if (op.edit === "move_row") return rowMove(w, h, op, r, index);
  if (op.edit === "delete_row") {
    const cut = G.rowGoes(g, r);
    if (!cut.ok) return g.rows.length === 1 ? only(index, "deleteRow", cut.why) : merged(op.anchor);
    G.deleteRow(g, r);
    h.changes.push(`row ${r + 1} deleted ("${quote}")`);
    return null;
  }
  if (op.edit !== "add_row") return null;
  const to = op.where === "after" ? r + 1 : r;
  if (!G.rowCut(g, to).ok) return merged(op.anchor);
  if (op.cells.length !== g.widths.length)
    return counted(index, "addRow", op.cells.length, g.widths.length, "column");
  // A row put under the header row is a body row: it looks like the first, the batch's or, all deleted, as read.
  const underHead = r === 0 && op.where === "after" && h.piece.table?.flags.firstRow === true;
  const beside = underHead ? (g.rows[1] ?? h.read[1] ?? g.rows[r]) : g.rows[r];
  const cells = newCells(w, g, h.a, op, beside?.cells ?? [], { index, id: h.op, part: h.slide.part, read: h.read });
  if (!Array.isArray(cells)) return cells;
  G.addRow(g, to, { open: `<${h.a}tr`, h: beside?.h ?? 0, cells, tail: "", origin: null });
  h.changes.push(`row added ${op.where} row ${r + 1} ("${op.cells[0] ?? ""}")`);
  return null;
}

function columnEdit(
  w: DeckWork,
  h: Held,
  op: Edit,
  at: [number, number],
  index: number,
): RefusalReason | null {
  const g = h.grid;
  const [, c] = at;
  const quote = g.rows[0]?.cells[c]?.text ?? "";
  if (op.edit === "delete_column") {
    const cut = G.columnGoes(g, c);
    if (!cut.ok)
      return g.widths.length === 1 ? only(index, "deleteColumn", cut.why) : merged(op.anchor);
    G.deleteColumn(g, c, w.ctx.onlyAsked === true);
    h.changes.push(`column ${c + 1} deleted ("${quote}")`);
    h.fit ??= { why: "column", width: null, widths: null, index };
    return null;
  }
  if (op.edit !== "add_column") return null;
  const to = op.where === "after" ? c + 1 : c;
  if (!G.columnCut(g, to).ok) return merged(op.anchor);
  if (op.cells.length !== g.rows.length)
    return counted(index, "addColumn", op.cells.length, g.rows.length, "row");
  const beside = g.rows.map((row) => row.cells[c]);
  const cells = newCells(w, g, h.a, op, beside, { index, id: h.op, part: h.slide.part, read: h.read });
  if (!Array.isArray(cells)) return cells;
  G.addColumn(g, to, cells, w.ctx.onlyAsked === true ? (g.widths[c] ?? null) : null);
  h.changes.push(`column added ${op.where} column ${c + 1} ("${op.cells[0] ?? ""}")`);
  h.fit ??= { why: "column", width: null, widths: null, index };
  return null;
}

/**
 * size_columns, size_rows, size_text, rule_cells and mark_header: the table, by itself or a cell, sized, its text
 * sized, its cells ruled or its header marked in finishTables.
 */
function planSize(w: DeckWork, op: Size, index: number, id: OpId): RefusalReason | null {
  const r = unitAt(w.bound, op.anchor);
  if (!r.ok) return r.reason;
  const u = r.value;
  if (u.kind === "cell") {
    const text = cellText(u);
    if (!fold(text).includes(fold(op.expect))) return mismatch(w.bound, u.anchor, op.expect, text);
  } else if ((u.kind === "piece" || u.kind === "member") && u.piece.table !== null) {
    if (!pieceExpectOk(w.bound, u, op.expect))
      return mismatch(w.bound, u.anchor, op.expect, pieceLabels(w.bound, u)[0] ?? "");
  } else return wrongUnit(u, "a table, or a cell of one", null);
  const h = heldOf(w, u, index, id);
  if ("code" in h) return h;
  if (op.edit === "mark_header") {
    h.header = op.header;
    h.changes.push(op.header ? "first row marked as the header row" : "header row unmarked");
  } else if (op.edit === "size_text") {
    const sizes = cellSizes(w, h, op, index);
    if ("code" in sizes) return sizes;
    h.sizes = sizes;
    h.changes.push(`text set to ${op.sizePt}${typeof op.upTo === "number" ? ` to ${op.upTo}` : ""} pt`);
  } else if (op.edit === "rule_cells") {
    h.lines = { as: op.lines, index };
    h.changes.push(op.lines === null ? "its cells' own lines taken off" : "its cells' lines set");
  } else if (op.edit === "size_rows") {
    h.height = { emu: op.height, index };
    h.changes.push(`rows set to share ${inches(op.height)} in`);
  } else h.fit = { why: "asked", width: op.width, widths: op.widths, index };
  return null;
}

export function planEditTable(
  w: DeckWork,
  op: Edit,
  index: number,
  id: OpId,
): RefusalReason | null {
  if (
    op.edit === "size_columns" ||
    op.edit === "size_rows" ||
    op.edit === "mark_header" ||
    op.edit === "size_text" ||
    op.edit === "rule_cells"
  )
    return planSize(w, op, index, id);
  const r = unitAt(w.bound, op.anchor);
  if (!r.ok) return r.reason;
  const u = r.value;
  if (u.kind !== "cell")
    return wrongUnit(u, "a table cell: a row or column is named by any cell of it", null);
  const text = cellText(u);
  if (!(fold(op.expect) === "" ? fold(text) === "" : fold(text).includes(fold(op.expect))))
    return mismatch(w.bound, u.anchor, op.expect, text);
  const h = heldOf(w, u, index, id);
  if ("code" in h) return h;
  const at = G.placeOf(h.grid, u.body.cell ?? [0, 0]);
  if (at === null)
    return { code: "batch_overlap", first: h.index, second: index, anchor: op.anchor };
  if (op.edit === "color_cell") return cellColoured(w, h, op, at, index);
  return op.edit === "add_row" || op.edit === "delete_row" || op.edit === "move_row"
    ? rowEdit(w, h, op, at, index)
    : columnEdit(w, h, op, at, index);
}

/** Only its header marked, as PowerPoint's own box for it does, or its cells' colours set: its sizes stay as drawn. */
const looksOnly = (h: Held): boolean =>
  h.fit === null &&
  h.sizes === null &&
  h.height === null &&
  h.grid.rows.length === h.read.length &&
  h.grid.rows.every((r, i) => r.origin === i);

/** Within this of the height the rows need or have, a height asked is that one: half a hundredth of an inch. */
const SAME = IN / 200;

/**
 * The table's rows sharing the height a size_rows op asks, in the proportions they had, or why not: their text needs
 * more, or they have it. A row whose text was sized again takes the proportion of its new height.
 */
function heightTaken(w: DeckWork, h: Held, drawn: Drawn, sized: Sized): Sized | RefusalReason {
  if (h.height === null) return sized;
  const { emu, index } = h.height;
  const need = rowHeights(drawn, sized.widths, 0, w.ctx.fonts);
  const least = need.reduce((a, x) => a + x, 0);
  if (least > emu + SAME)
    return {
      code: "invalid_input",
      issues: [
        {
          path: `ops[${index}].height`,
          problem: `its rows need h ${inches(least)} for their text, more than h ${inches(emu)}`,
          expected: `h ${inches(least)} or more`,
          didYouMean: null,
        },
      ],
    };
  const was = h.grid.rows.map((r, i) => (r.h > 0 ? r.h : (sized.heights[i] ?? 0)));
  if (h.changes.length === 1 && h.fit === null && Math.abs(was.reduce((a, x) => a + x, 0) - emu) <= SAME)
    return { code: "no_change", index, why: "already_formatted" };
  return { ...sized, heights: sharedRows(was, need, Math.max(emu, least)), said: "" };
}

/** Each held grid written back once, measured, mapped and told. */
export function finishTables(w: DeckWork): RefusalReason | null {
  for (const h of HELD.get(w)?.values() ?? []) {
    headerInPlace(w, h);
    if (h.sizes !== null) sizeText(h.grid, h, h.sizes);
    if (h.lines !== null && !ruled(h.grid, h, h.lines.as) && h.changes.length === 1)
      return { code: "no_change", index: h.lines.index, why: "already_formatted" };
    const first = frameOf(h, h.grid.rows.map((r) => r.h));
    const drawn = drawnWith(w, h.slide, first.xml, () => undefined, first);
    if (typeof drawn === "string")
      return { code: "core_fault", guard: "post_write_check", id: drawn };
    const isAsked = h.fit?.why === "asked" || h.sizes !== null;
    const measured = looksOnly(h) ? asDrawn(h.grid) : w.ctx.onlyAsked === true && !isAsked ? asPut(w, h, drawn) : gridSized(w, h, drawn);
    if ("code" in measured) return measured;
    const sized = heightTaken(w, h, drawn, measured);
    if ("code" in sized) return sized;
    const heights = sized.heights;
    const extent = extentOf(h.piece, sized.widths, heights, isAsked || h.height !== null);
    const out = frameOf(h, heights, sized.x, extent);
    const rows = (h.piece.table?.rows ?? []).map((_, r0) => {
      const at = h.grid.rows.findIndex((row) => row.origin === r0);
      return at < 0 ? null : at;
    });
    const cols = (h.piece.table?.cols ?? []).map((_, c0) => {
      for (const row of h.grid.rows) {
        const at = row.cells.findIndex((c) => c.origin?.[1] === c0);
        if (at >= 0) return at;
      }
      return null;
    });
    const made = h.grid.rows.flatMap((row, r) =>
      row.cells.flatMap((c, k) =>
        c.origin === null && c.anchor !== null ? [{ anchor: c.anchor, row: r, col: k }] : [],
      ),
    );
    w.tables.push({
      op: h.op,
      slide: h.slide,
      anchor: h.anchor,
      from: out.from,
      to: out.to,
      xml: out.xml,
      rows,
      cols,
      made,
    });
    declareRestyled(w, h);
    told(w, h, sized, extent);
  }
  return null;
}

function told(w: DeckWork, h: Held, s: Sized, extent: ReturnType<typeof extentOf>): void {
  const heights = s.heights;
  const slide = w.slideNumber(h.slide);
  const cells = h.grid.rows.map((r) => r.cells.map((c) => ({ text: c.text, anchor: c.anchor ?? h.anchor })));
  const was = h.piece.table?.rows.reduce((a, r) => a + r.h, 0) ?? 0;
  const now = heights.reduce((a, x) => a + x, 0);
  const { x, y } = { x: s.x ?? h.piece.box.x, y: h.piece.box.y };
  followsEdit(w, h.op, h.slide, y + was, y + now);
  const bottom = y + now - w.state.deck.size.cy;
  const right = x + s.widths.reduce((a, c) => a + c, 0) - w.state.deck.size.cx;
  const off = (by: number, side: string): string =>
    by > 0 ? `; ⚑ it runs ${(by / IN).toFixed(2)} in off the ${side} of the slide` : "";
  const tall = `now ${(now / IN).toFixed(2)} in tall, was ${(was / IN).toFixed(2)} in${off(bottom, "bottom")}${off(right, "right")}`;
  tableTold(
    w,
    {
      op: h.op,
      slide,
      anchor: h.anchor,
      what: `${[...h.changes, ...(s.said === "" ? [] : [s.said])].join("; ")}; ${tall}`,
      styleId: h.piece.table?.style ?? "",
      widths: s.widths,
      heights,
      extent,
      box: null,
      footer: footerTop(w.state.deck, h.slide),
      x,
      y,
      approximate: s.approximate,
      narrow: s.narrow,
      right: [],
      header: h.header ?? h.piece.table?.flags.firstRow ?? false,
      cells,
    },
    false,
  );
  cellsMade(
    w,
    h.op,
    slide,
    h.grid.rows.flatMap((row) =>
      row.cells.flatMap((c) =>
        c.origin === null && c.anchor !== null ? [{ text: c.text, anchor: c.anchor }] : [],
      ),
    ),
  );
}
