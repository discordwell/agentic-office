// edit_table: rows and columns added beside, or deleted at, the row or column of a cell the batch names, `expect` being
// that cell's text. Every op on one table edits one grid (grid.ts) in the batch's order, so "delete rows 3 and 5" is
// one call; finishTables then writes each grid back into its frame once, its rows measured again so none is shorter
// than its text, and declares the table at its new box and its new cells. A column added or deleted, or a size_columns
// op, sizes the columns again by their text (fit.ts).
import type { RefusalReason } from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import type { AnchorId, OpId, TableOp } from "@agentic-office/types";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import type { PieceModel, SlideModel } from "../../pml/index.ts";
import { A, descendants, kids } from "../../pml/xml.ts";
import { plainText } from "../../pieces/text.ts";
import { childElements, elementRange, localName, tagName } from "../../xml/access.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { mismatch, pieceExpectOk, pieceLabels } from "../expect.ts";
import { wrongUnit } from "../target.ts";
import { unitAt, type Unit } from "../units.ts";
import type { DeckWork } from "../work.ts";
import { cellXml } from "./cells.ts";
import * as G from "./grid.ts";
import { asDrawn, gridSized, type Fit, type Sized } from "./fit.ts";
import { cellLookAt } from "./look.ts";
import { drawnWith } from "./measure.ts";
import { footerTop } from "./rows.ts";
import { frameOf } from "./rewrite.ts";
import { cellsMade, tableTold } from "./said.ts";
import { cellAtSize, declarationsAt } from "./text-size.ts";

type Edit = Extract<TableOp, { op: "edit_table" }>;
type Size = Extract<Edit, { edit: "size_columns" | "mark_header" | "size_text" }>;
type Cell = Extract<Unit, { kind: "cell" }>;
/** A table piece, or a cell of one: its slide, the table and the table's path. */
type Holder = Pick<Cell, "slide" | "path" | "piece">;

interface Held {
  readonly grid: G.Grid;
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
  /** Its cells' text set to this size in points, its rows then as tall as their text; null: as it is. */
  sizePt: number | null;
}
const HELD = new WeakMap<DeckWork, Map<AnchorId, Held>>();

const fold = (s: string): string => foldMap(s).folded.replace(/\s+/gu, " ").trim().toLowerCase();
const cellText = (u: Cell): string => u.body.body.paragraphs.map(plainText).join(" ");

function gridOf(w: DeckWork, u: Holder, t: XmlTokens, a: string): G.Grid {
  const table = u.piece.table;
  const tbl = descendants(t, u.piece.src.token, "tbl", A)[0] ?? -1;
  const rows = tbl < 0 ? [] : kids(t, tbl, "tr", A);
  return {
    widths: [...(table?.cols ?? [])],
    rows: rows.map((tr, r) => {
      const model = table?.rows[r];
      const tcs = kids(t, tr, "tc", A);
      const tail = childElements(t, tr)
        .filter((c) => localName(tagName(t, c)) !== "tc")
        .map((c) => {
          const g = elementRange(t, c);
          return t.source.slice(g.from, g.to);
        })
        .join("");
      return {
        open: `<${a}tr`,
        h: model?.h ?? 0,
        tail,
        origin: r,
        cells: tcs.map((tc, c): G.GridCell => {
          const m = model?.cells[c];
          const g = elementRange(t, tc);
          return {
            xml: t.source.slice(g.from, g.to),
            text: m === undefined ? "" : m.text.paragraphs.map(plainText).join(" "),
            origin: [r, c],
            anchor: w.bound.anchorOf(u.slide.key, "cell", [...u.path, r, c]),
            look: m === undefined ? null : cellLookAt(t, m),
            gridSpan: m?.gridSpan ?? 1,
            rowSpan: m?.rowSpan ?? 1,
            hMerge: m?.hMerge ?? false,
            vMerge: m?.vMerge ?? false,
          };
        }),
      };
    }),
  };
}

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
  const held: Held = {
    grid: gridOf(w, u, t, `${a}:`),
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
    sizePt: null,
  };
  map.set(anchor, held);
  return held;
}

const merged = (anchor: AnchorId): RefusalReason => ({
  code: "unsupported_in_v1",
  capability: "table_merge",
  anchor,
});
const only = (index: number, field: string, why: string): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: `ops[${index}].${field}`,
      problem: why,
      expected: "delete the whole table with doc.delete",
      didYouMean: null,
    },
  ],
});
const counted = (
  index: number,
  field: string,
  got: number,
  want: number,
  what: string,
): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: `ops[${index}].${field}`,
      problem: `${got} cells`,
      expected: `${want} cells, one per ${what}`,
      didYouMean: null,
    },
  ],
});

function newCell(
  w: DeckWork,
  h: Held,
  text: string,
  beside: G.GridCell | undefined,
  index: number,
  path: string,
): G.GridCell | RefusalReason {
  const look = beside?.look ?? null;
  const x = cellXml(w, h.a, { text, look, right: false, sizePt: null }, index, path);
  if ("code" in x) return x;
  return {
    xml: x.xml,
    text: x.text,
    origin: null,
    anchor: w.mint(h.op),
    look,
    gridSpan: 1,
    rowSpan: 1,
    hMerge: false,
    vMerge: false,
  };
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
  const beside = g.rows[r];
  const cells: G.GridCell[] = [];
  for (const [c, text] of op.cells.entries()) {
    const cell = newCell(w, h, text, beside?.cells[c], index, `ops[${index}].addRow[${c}]`);
    if ("code" in cell) return cell;
    cells.push(cell);
  }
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
    G.deleteColumn(g, c);
    h.changes.push(`column ${c + 1} deleted ("${quote}")`);
    h.fit ??= { why: "column", width: null, widths: null, index };
    return null;
  }
  if (op.edit !== "add_column") return null;
  const to = op.where === "after" ? c + 1 : c;
  if (!G.columnCut(g, to).ok) return merged(op.anchor);
  if (op.cells.length !== g.rows.length)
    return counted(index, "addColumn", op.cells.length, g.rows.length, "row");
  const cells: G.GridCell[] = [];
  for (const [r, text] of op.cells.entries()) {
    const cell = newCell(w, h, text, g.rows[r]?.cells[c], index, `ops[${index}].addColumn[${r}]`);
    if ("code" in cell) return cell;
    cells.push(cell);
  }
  G.addColumn(g, to, cells);
  h.changes.push(`column added ${op.where} column ${c + 1} ("${op.cells[0] ?? ""}")`);
  h.fit ??= { why: "column", width: null, widths: null, index };
  return null;
}

/**
 * size_columns, size_text and mark_header: the table, by itself or a cell, sized, its text sized or its header marked
 * in finishTables.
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
    h.sizePt = op.sizePt;
    h.changes.push(`text set to ${op.sizePt} pt`);
  } else h.fit = { why: "asked", width: op.width, widths: op.widths, index };
  return null;
}

export function planEditTable(
  w: DeckWork,
  op: Edit,
  index: number,
  id: OpId,
): RefusalReason | null {
  if (op.edit === "size_columns" || op.edit === "mark_header" || op.edit === "size_text")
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
  return op.edit === "add_row" || op.edit === "delete_row"
    ? rowEdit(w, h, op, at, index)
    : columnEdit(w, h, op, at, index);
}

const headerOnly = (h: Held): boolean =>
  h.header !== null &&
  h.fit === null &&
  h.sizePt === null &&
  h.grid.rows.every((r, i) => r.origin === i);

/** Every cell of the grid at its new text size, each row then free to be as tall as its text at that size. */
function sizeText(h: Held): void {
  const pt = h.sizePt;
  if (pt === null) return;
  const declared = declarationsAt(h.t, h.piece.src.token);
  h.grid.rows = h.grid.rows.map((row) => ({
    ...row,
    h: 0,
    cells: row.cells.map((c) => ({ ...c, xml: cellAtSize(c.xml, h.a, declared, pt) })),
  }));
}

/** Each held grid written back once, measured, mapped and told. */
export function finishTables(w: DeckWork): RefusalReason | null {
  for (const h of HELD.get(w)?.values() ?? []) {
    sizeText(h);
    const first = frameOf(
      h,
      h.grid.rows.map((r) => r.h),
    );
    const drawn = drawnWith(w, h.slide, first.xml, () => undefined, first);
    if (typeof drawn === "string")
      return { code: "core_fault", guard: "post_write_check", id: drawn };
    // A header row marked alone leaves every row and column as drawn, as PowerPoint's Header Row box does.
    const sized = headerOnly(h) ? asDrawn(h.grid) : gridSized(w, h, drawn);
    if ("code" in sized) return sized;
    const heights = sized.heights;
    const out = frameOf(h, heights, sized.x);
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
    told(w, h, sized);
  }
  return null;
}

function told(w: DeckWork, h: Held, s: Sized): void {
  const heights = s.heights;
  const slide = w.slideNumber(h.slide);
  const cells = h.grid.rows.map((row) =>
    row.cells.map((c) => ({ text: c.text, anchor: c.anchor ?? h.anchor })),
  );
  const was = h.piece.table?.rows.reduce((a, r) => a + r.h, 0) ?? 0;
  const now = heights.reduce((a, x) => a + x, 0);
  const x = s.x ?? h.piece.box.x;
  const bottom = h.piece.box.y + now - w.state.deck.size.cy;
  const right = x + s.widths.reduce((a, c) => a + c, 0) - w.state.deck.size.cx;
  const IN = 914_400;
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
      box: null,
      footer: footerTop(w.state.deck, h.slide),
      x,
      y: h.piece.box.y,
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
