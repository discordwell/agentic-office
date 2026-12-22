// add_table: a table on a slide, in the place of the empty content placeholder the op names or the slide holds, or in
// the box it sends, else in the master's content area; with no box sent, in the largest part of that place no other
// piece's ink reaches that holds it, refused when it is taller than every such part. Its cells take the deck's table
// look (look.ts), its columns are sized to their text and its rows to their lines (measure.ts), the rows of a table
// given a box sharing its height (rows.ts), and the receipt says whether the table fits its box or by how much it does
// not. The placeholder it fills goes, and the table takes its p:ph, as PowerPoint writes a table inserted into a
// content placeholder. A composed op's table part is measured and written by the same two steps, with its marks and
// its rows stretched to its part.
import { LEAST_PT, type RefusalReason } from "@agentic-office/contracts";
import type { Emu, NewTable, OpId, TableOp } from "@agentic-office/types";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { masterOf, pieceAt } from "../../pml/index.ts";
import { A, P } from "../../pml/xml.ts";
import { deletePiece } from "../delete.ts";
import { inkOn, type Paint } from "../shapes/paint.ts";
import { wrongUnit } from "../target.ts";
import { clearOf, crowdedBy, placeOf, type Placed } from "../content-area.ts";
import { unitAt } from "../units.ts";
import type { DeckWork } from "../work.ts";
import { cellXml, numberColumns, type CellMark } from "./cells.ts";
import { followsNew } from "./follow.ts";
import { frameXml, type FrameSpec } from "./frame.ts";
import { tableLook, type TableLook } from "./look.ts";
import { columnWidths, type Drawn } from "../../pieces/columns.ts";
import { fitWidths } from "../../pieces/fit-widths.ts";
import { cellSize } from "../../pieces/text-sizes.ts";
import { drawnWith, rowHeights } from "./measure.ts";
import { inRoom } from "./room.ts";
import { footerTop, sharedRows } from "./rows.ts";
import { cellsMade, tableTold } from "./said.ts";
import { writeThemeStyle } from "./style.ts";
import { withTotal } from "./total.ts";

type Add = Extract<TableOp, { op: "add_table" }>;

function targetOf(w: DeckWork, op: Add, index: number): Placed | RefusalReason {
  const r = unitAt(w.bound, op.anchor);
  if (!r.ok) return r.reason;
  const placed = placeOf(w, r.value, op.box);
  if (placed === "wrong")
    return wrongUnit(r.value, "a slide, or an empty content placeholder of one", null);
  if (placed !== "none") return placed;
  return {
    code: "invalid_input",
    issues: [
      {
        path: `ops[${index}].at`,
        problem: "the slide has no empty content placeholder and its master no content area",
        expected: 'a box in inches: {"x":0.9,"y":2,"w":11.5,"h":4}',
        didYouMean: null,
      },
    ],
  };
}

/** A composed table's marks: its cells in the middle of their rows, one column or row emphasised. */
export interface TableMarks {
  readonly column: number | null;
  readonly row: number | null;
  readonly badge: string | null;
  readonly badgePt: number;
}

function markOf(
  m: (TableMarks & { readonly badgeInk: Paint }) | null,
  r: number,
  c: number,
): CellMark | undefined {
  if (m === null) return undefined;
  const head = (m.column === c && r === 0) || (m.row === r && c === 0);
  const body = m.column === c || m.row === r;
  return {
    middle: true,
    emphasis: head ? "head" : body ? "body" : null,
    badge: head ? m.badge : null,
    badgePt: m.badgePt,
    badgeInk: m.badgeInk,
  };
}

interface Cells {
  readonly xml: string[][];
  readonly text: string[][];
  /** The cells that hold a badge's paragraph above their text. */
  readonly badged: boolean[][];
}

/** Each row's cells as XML with their plain text, or the refusal one earns. */
function cellsOf(
  w: DeckWork,
  target: Placed,
  a: string,
  op: NewTable,
  look: TableLook,
  marks: TableMarks | null,
  index: number,
): Cells | RefusalReason {
  const right = numberColumns(op.rows, op.header).map((n) => n && look.figuresRight);
  // The head's badge in accent2 on its tx2 fill (cells.ts), where that reads.
  const inked =
    marks === null
      ? null
      : {
          ...marks,
          badgeInk: inkOn(
            w,
            target.slide.slide,
            { ref: "accent2" },
            { ref: "tx2" },
            marks.badgePt,
            true,
          ),
        };
  const xml: string[][] = [];
  const text: string[][] = [];
  const badged: boolean[][] = [];
  for (const [r, row] of op.rows.entries()) {
    const body =
      look.body.length === 0
        ? null
        : (look.body[(r - (op.header ? 1 : 0)) % look.body.length] ?? null);
    const cellLook = r === 0 && op.header ? look.header : body;
    xml.push([]);
    text.push([]);
    badged.push([]);
    for (const [c, t] of row.entries()) {
      const mark = markOf(inked, r, c);
      badged.at(-1)?.push(mark?.badge != null);
      const spec = {
        text: t,
        part: target.slide.slide.part,
        look: cellLook,
        right: right[c] ?? false,
        apart: marks === null && look.grows && right[c] === true && right[c + 1] === false,
        middle: true,
        sizePt: op.sizePt,
        ...(mark === undefined ? {} : { mark }),
      };
      const x = cellXml(w, a, spec, index, `ops[${index}].rows[${r}][${c}]`);
      if ("code" in x) return x;
      xml.at(-1)?.push(x.xml);
      text.at(-1)?.push(x.text);
    }
  }
  return { xml, text, badged };
}

const sum = (xs: readonly number[]): number => xs.reduce((s, x) => s + x, 0);

const fault = (id: string): RefusalReason => ({
  code: "core_fault",
  guard: "post_write_check",
  id,
});

/**
 * A composed table's columns: the first, its rows' labels, as wide as its longest label on one line (a quarter of the
 * table at most), and the options after it alike, so none looks favoured but the emphasised one (the option with the
 * longest words took 4.35 in beside 3.26 in).
 */
function compared(natural: readonly number[], total: number): Emu[] {
  const n = natural.length;
  const first = Math.floor(Math.min(natural[0] ?? 0, total / 4));
  const each = Math.floor((total - first) / Math.max(1, n - 1));
  const last = total - first - each * (n - 2);
  return natural.map((_, c) => (c === 0 ? first : c === n - 1 ? last : each) as Emu);
}

/** A table measured for its place, before it is written: its look, cells, columns and rows' heights. */
export interface Measured {
  readonly look: TableLook;
  readonly cells: Cells;
  readonly widths: readonly Emu[];
  readonly heights: readonly Emu[];
  readonly approximate: boolean;
  readonly narrow: boolean;
  /** The size its text is set at for its words to fit its columns (wordsWhole); null where it keeps its own. */
  readonly smaller: number | null;
  readonly prefixes: { readonly p: string; readonly a: string };
}

/** The theme colours of the slide a table goes on. */
const colorsOf = (w: DeckWork, target: Placed) =>
  masterOf(w.state.deck, target.slide.slide)?.theme.colors;

/** The table's frame at `target`'s place with these widths and heights, and its alt text. */
function frameAt(
  target: Placed,
  m: Pick<Measured, "look" | "cells" | "prefixes">,
  id: number,
  cols: readonly Emu[],
  heights: readonly Emu[],
  alt: string | null = null,
): string {
  const ph = target.ph ? (target.placeholder?.piece.placeholder ?? null) : null;
  const spec: FrameSpec = {
    id,
    name: `Table ${id - 1}`,
    placeholder: ph === null ? null : { idx: ph.idx, type: ph.type === "tbl" ? "tbl" : null },
    x: target.box.x,
    y: target.box.y,
    cols,
    rows: m.cells.xml.map((xs, r) => ({ h: heights[r] ?? (370_840 as Emu), cells: xs })),
    styleId: m.look.styleId,
    flags: m.look.flags,
    alt,
  };
  return frameXml(m.prefixes.p, m.prefixes.a, spec);
}

/**
 * The size at which ao's own columns break no word of a table whose line names neither widths nor a size: the largest
 * one under all its cells' that its longest words fit side by side at; null where they fit as they are, or at no size a
 * room reads.
 */
function wordsWhole(w: DeckWork, op: NewTable, d: Drawn, least: number, total: number): number | null {
  if (op.widths !== null || op.sizePt !== null || least <= total) return null;
  const rows = pieceAt(d.slide.pieces, d.path)?.table?.rows ?? [];
  const own = rows.flatMap((row, r) => row.cells.flatMap((cell, c) => cellSize(d, r, c, cell) ?? []));
  for (let pt = Math.ceil(Math.min(...own)) - 1; own.length > 0 && pt >= LEAST_PT; pt--)
    if (sum(columnWidths(d, w.ctx.fonts, () => pt).least) <= total) return pt;
  return null;
}

/** The table drawn into a copy of the draft at `target`'s width and measured: its columns to their text, its rows. */
export function measureTable(
  w: DeckWork,
  target: Placed,
  op: NewTable,
  marks: TableMarks | null,
  index: number,
): Measured | RefusalReason {
  const part = target.slide.slide.part;
  const t = w.plan.tokens(part);
  const p = prefixFor(t, P);
  const a = prefixFor(t, A);
  if (p === null || a === null) return fault(`prefixes of ${part}`);
  const look = withTotal(tableLook(w, target.slide.slide, op.header), op);
  const cells = cellsOf(w, target, `${a}:`, op, look, marks, index);
  if ("code" in cells) return cells;
  const prefixes = { p: `${p}:`, a: `${a}:` };
  const n = op.rows[0]?.length ?? 1;
  const style = look.write && !w.themeStyle;
  const even = Array.from({ length: n }, () => Math.floor(target.box.w / n) as Emu);
  const drawn = drawnWith(
    w,
    target.slide.slide,
    frameAt(target, { look, cells, prefixes }, 1, even, []),
    (plan) => {
      if (style)
        writeThemeStyle(plan, w.state.deck.part, look.part, w.ctx.usedParts, colorsOf(w, target));
    },
  );
  if (typeof drawn === "string") return fault(drawn);
  const measured = columnWidths(drawn, w.ctx.fonts);
  const box = target.box.w;
  const least = sum(measured.least);
  const smaller = wordsWhole(w, op, drawn, least, box);
  if (smaller !== null) {
    const m = measureTable(w, target, { ...op, sizePt: smaller }, marks, index);
    return "code" in m ? m : { ...m, smaller };
  }
  const sized = marks === null ? fitWidths(measured, box) : compared(measured.natural, box);
  const widths = op.widths ?? sized;
  // Rows as tall as the deck's table's where the table fits its place so; else each as tall as its text needs.
  const kept = rowHeights(drawn, widths, look.rowH ?? 0, w.ctx.fonts);
  const heights =
    look.rowH !== null && sum(kept) > target.box.h
      ? rowHeights(drawn, widths, 0, w.ctx.fonts)
      : kept;
  return {
    look,
    cells,
    widths,
    heights,
    approximate: measured.approximate,
    narrow: op.widths === null && least > target.box.w,
    smaller: null,
    prefixes,
  };
}

/** The measured table written at `target`'s place, its rows `heights` tall; the placeholder it takes goes. */
export function writeTable(
  w: DeckWork,
  target: Placed,
  op: NewTable,
  m: Measured,
  heights: readonly Emu[],
  at: { readonly index: number; readonly id: OpId; readonly marked: string },
): RefusalReason | null {
  const part = target.slide.slide.part;
  const shapeId = w.shapeIds.next(part, w.plan.tokens(part));
  if (target.placeholder !== null) {
    const gone = deletePiece(w, target.placeholder, at.index, at.id, !target.ph);
    if (gone !== null) return gone;
  }
  if (m.look.write && !w.themeStyle) {
    writeThemeStyle(w.plan, w.state.deck.part, m.look.part, w.ctx.usedParts, colorsOf(w, target));
    w.themeStyle = true;
  }
  const anchor = w.mint(at.id);
  const anchors = m.cells.text.map((row) => row.map(() => w.mint(at.id)));
  w.pieces.push({
    op: at.id,
    slide: target.slide.slide,
    xml: frameAt(target, m, shapeId, m.widths, heights, op.alt),
    anchor,
    paragraphs: [],
    id: shapeId,
    cells: anchors,
  });
  const slide = w.slideNumber(target.slide.slide);
  const told = m.cells.text.map((row, r) =>
    row.map((text, c) => ({ text, anchor: anchors[r]?.[c] ?? anchor })),
  );
  tableTold(
    w,
    {
      op: at.id,
      slide,
      anchor,
      what: `${target.where}${at.marked}`,
      styleId: m.look.styleId,
      widths: m.widths,
      heights,
      box: target.box,
      footer: footerTop(w.state.deck, target.slide.slide),
      x: target.box.x,
      y: target.box.y,
      approximate: m.approximate,
      narrow: m.narrow,
      smaller: m.smaller,
      right: numberColumns(op.rows, op.header).map((n) => n && m.look.figuresRight),
      header: op.header,
      cells: told,
    },
    true,
  );
  // A cell with a badge holds two paragraphs, so the guard checks it is there, not one line of its text.
  const badged = told.map((row, r) =>
    row.map((c, k) => ({ ...c, badge: m.cells.badged[r]?.[k] === true })),
  );
  cellsMade(w, at.id, slide, badged.flat());
  return null;
}

export function planAddTable(w: DeckWork, op: Add, index: number, id: OpId): RefusalReason | null {
  const placed = targetOf(w, op, index);
  if ("code" in placed) return placed;
  const height = (at: Placed): number | null => {
    const m = measureTable(w, at, op, null, index);
    return "code" in m ? null : sum(m.heights);
  };
  const target =
    op.box === null
      ? clearOf(w, placed, index, (at) => (height(at) ?? Infinity) <= at.box.h)
      : placed;
  if ("code" in target) return target;
  const m = measureTable(w, target, op, null, index);
  if ("code" in m) return m;
  // In a place other pieces narrowed, a taller table would be drawn over them.
  const need = sum(m.heights);
  if (target.narrowed && need > target.box.h)
    return crowdedBy(target.box, index, "the table", need);
  if (op.box !== null) {
    const shared = sharedRows(m.heights.map(() => 1), m.heights, op.box.h);
    return writeTable(w, target, op, m, shared, { index, id, marked: "" });
  }
  const { measured, heights } =
    op.sizePt === null
      ? inRoom(w, target, m, (sizePt) => measureTable(w, target, { ...op, sizePt }, null, index))
      : { measured: m, heights: m.heights };
  const wrote = writeTable(w, target, op, measured, heights, { index, id, marked: "" });
  if (wrote === null) followsNew(w, id, target.slide.slide, target.box.y + heights.reduce((a, h) => a + h, 0));
  return wrote;
}
