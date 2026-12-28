// How wide a cell's shown value is against its column. Excel measures a column in digits of the default font, plus 5
// pixels of padding (5/7 of a digit at Calibri 11). A number or a date in a format other than General that is wider
// than its column shows "###"; General drops digits to fit, and text runs into the next cell, or is cut off where
// that cell holds something, as print shows it. A cell's text is measured with its face's advances, or those of the
// face nearest to it (near.ts), in digits of the default font; text is cut off only where it would be at the least the
// face is likely to take. The lines wrapped text takes are counted by the character (textWidth), inferred from
// Calibri's metrics: a digit each, a narrow one half, a capital 1.2 and M, W, m, w, @ and % 1.6, an East Asian letter
// two and a half-width one a digit, times the cell's font size over the default font's, and 1.1 when bold.
import { MAX_COLS, type XfIndex } from "@agentic-office/types";
import { letterEm } from "../fit/index.ts";
import { emsOf, nearFace, type NearFace } from "../fit/near.ts";
import { HOLDS, HOLDS_BITS, once, type CellModel, type CellRows, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import { isFilled, valueOf } from "./grid.ts";
import { regionsOf } from "./regions.ts";
import { shownText } from "./shown.ts";

export const PADDING: number = 5 / 7;
/** The widest column a write makes, and the one margin it leaves past the widest value. */
export const MAX_WIDTH = 60;
const MARGIN = 1;
/** A step of indent, in digits of the default font: three spaces (ECMA-376 Part 1, 18.8.1), 9 pixels at Calibri 11. */
export const INDENT_STEP: number = 9 / 7;
const NARROW = new Set(" .,:;'!|()[]{}/-ilIjft");
const WIDE = new Set("MWmw@%");
/** Digits to an em, about: a digit of most faces is half as wide as an East Asian letter. */
const EM = 2;

export function textWidth(text: string): number {
  let w = 0;
  for (const ch of text)
    w += NARROW.has(ch) ? 0.5 : WIDE.has(ch) ? 1.6 : ch >= "A" && ch <= "Z" ? 1.2 : (letterEm(ch) ?? 1 / EM) * EM;
  return w;
}

export function columnWidth(sheet: SheetModel, col: number): number {
  return sheet.cols.get(col)?.size ?? sheet.defaultWidth;
}

/** The width a write gives a column whose widest value needs `need`, up to `most`. */
export const widthFor = (need: number, most: number = MAX_WIDTH): number =>
  Math.min(most, Math.ceil(need + MARGIN));

const inMerge = (sheet: SheetModel, c: CellModel): boolean =>
  sheet.merges.some(
    (m) =>
      m.left < m.right &&
      c.at.row >= m.top &&
      c.at.row <= m.bottom &&
      c.at.col >= m.left &&
      c.at.col <= m.right,
  );

/** A number or a date in a format of its own, which too narrow a column shows as "###". */
function mayHash(model: WorkbookModel, c: CellModel): boolean {
  if (valueOf(c)?.kind !== "number") return false;
  const kind = model.styles.classOf(c.xf)?.numberFormat.kind ?? "general";
  return kind !== "general" && kind !== "text";
}

export interface CellNeed {
  /** The column width the shown value needs, padding and indent included. */
  readonly need: number;
  /** The least it is likely to need: `need` itself where the pack has the cell's face. */
  readonly least: number;
  /** Too narrow a column shows "###" for it. */
  readonly hashes: boolean;
}

/**
 * What a cell needs of its column; null for one no width concerns: empty, wrapped text, or in a merge across columns.
 * Excel wraps only text: a number or a date in a wrapped cell still shows "###" in too narrow a column.
 */
export function cellNeed(model: WorkbookModel, sheet: SheetModel, c: CellModel): CellNeed | null {
  const v = valueOf(c);
  const cls = model.styles.classOf(c.xf);
  if (v === null || (cls?.align.wrap === true && v.kind === "text") || inMerge(sheet, c))
    return null;
  const text = shownText(c, model).shown;
  if (text.trim() === "") return null;
  const { need, least } = textNeed(model, c.xf, text);
  const indent = (cls?.align.indent ?? 0) * INDENT_STEP;
  return {
    need: need + indent,
    least: least + indent,
    hashes: mayHash(model, c),
  };
}

const PLAIN = { name: "Calibri", size: 11, bold: false, italic: false };

/** A digit of the workbook's default font, by which its columns are measured. */
const digitOf = (model: WorkbookModel): number =>
  once(model.styles, "digit", [], () => {
    const base = model.styles.classOf(0 as XfIndex)?.font ?? PLAIN;
    return emsOf("0", nearFace(base.name, false, false)) * (base.size > 0 ? base.size : PLAIN.size);
  });

/** The width a text needs in its cell's face, padding included, in digits of the default font. */
export function textNeed(
  model: WorkbookModel,
  xf: XfIndex,
  text: string,
): { readonly need: number; readonly least: number } {
  const font = model.styles.classOf(xf)?.font ?? PLAIN;
  const face = nearFace(font.name, font.bold, font.italic);
  const width = (emsOf(text, face) * font.size) / digitOf(model);
  return { need: width + PADDING, least: width * face.least + PADDING };
}

/** A face the pack lacks, and the one its texts are measured with. */
export interface StandIn {
  readonly font: string;
  readonly as: string;
  /** The other face is known to be about as wide, not only of its class. */
  readonly known: boolean;
}

/** What stands in for a cell's face where its text is measured; null for a face of the pack. */
export function standInOf(model: WorkbookModel, xf: XfIndex): StandIn | null {
  const font = model.styles.classOf(xf)?.font ?? PLAIN;
  const { by } = nearFace(font.name, font.bold, font.italic);
  return by === null ? null : { font: font.name, ...by };
}

/** The cell shows "###" at its column's width now. */
export function showsHashes(model: WorkbookModel, sheet: SheetModel, c: CellModel): boolean {
  const n = mayHash(model, c) ? cellNeed(model, sheet, c) : null;
  return n !== null && n.need > columnWidth(sheet, c.at.col);
}

/** Text cut off in print: the width its own column needs to show it whole, and whether the cell holding something
 * that cuts it is the next one, not one past empty cells. */
export interface Cut {
  readonly need: number;
  readonly next: boolean;
}

/**
 * The empty cells' width a cell's text runs over on one side, `step` -1 for the left, up to the first cell holding
 * something; null when none does on that side, so the text runs on.
 */
function room(
  sheet: SheetModel,
  c: CellModel,
  step: -1 | 1,
): { width: number; next: boolean } | null {
  // The next cell most often ends it, and no other of the row is made then.
  const beside = sheet.cells.get(c.at.row, c.at.col + step);
  if (beside !== undefined && isFilled(beside)) return { width: 0, next: true };
  const cells = sheet.cells.row(c.at.row);
  let stop: number | null = null;
  for (let k = step > 0 ? 0 : cells.length - 1; stop === null && k >= 0 && k < cells.length; k += step) {
    const x = cells[k];
    if (x !== undefined && (x.at.col - c.at.col) * step > 0 && isFilled(x)) stop = x.at.col;
  }
  if (stop === null) return null;
  let width = 0;
  for (let col = c.at.col + step; col !== stop; col += step) width += columnWidth(sheet, col);
  return { width, next: stop === c.at.col + step };
}

/** Whether the cell right of a cell is of its table's next column, one with a heading: empty in this row until somebody fills it. */
function isBeforeColumn(model: WorkbookModel, sheet: SheetModel, { at: { row, col } }: CellModel): boolean {
  const isHeaded = (header: number): boolean => {
    const head = sheet.cells.get(header, col + 1);
    return head !== undefined && isFilled(head);
  };
  return regionsOf(sheet, model).some(({ headerRow, range }) => headerRow !== null && headerRow < row && row <= range.bottom && range.left <= col && col < range.right && isHeaded(headerRow));
}

/** Whether a text shows whole over the empty cells left of it, set at the right of its cell. */
export function runsLeft(model: WorkbookModel, sheet: SheetModel, c: CellModel): boolean {
  const side = room(sheet, c, -1);
  let width = side?.width ?? 0;
  if (side === null) for (let col = c.at.col - 1; col > 0; col--) width += columnWidth(sheet, col);
  return (cellNeed(model, sheet, c)?.need ?? Infinity) <= columnWidth(sheet, c.at.col) + width;
}

/**
 * Text wider than its column that runs over the empty cells beside it into one holding something: right of it, left
 * when it is right aligned, either side when centred. Print cuts it off there. Its column needs the less for the empty
 * cells it runs over, but not for those of its table's next columns, which are there to be filled. Null for text that
 * shows whole, or lacks no more than its padding. `more`: digits it needs besides, as an indent to come does.
 */
export function cutOf(model: WorkbookModel, sheet: SheetModel, c: CellModel, more = 0): Cut | null {
  const now = valueOf(c)?.kind === "text" ? cellNeed(model, sheet, c) : null;
  // A text that only wants the padding loses a pixel or two of its last letter, which nobody sees.
  const n = now === null ? null : { need: now.need + more, least: now.least + more - PADDING };
  const own = columnWidth(sheet, c.at.col);
  if (n === null || n.least <= own) return null;
  const h = model.styles.classOf(c.xf)?.align.horizontal ?? null;
  if (h === "center" || h === "centerContinuous") {
    // Text centred in its cell runs as far each way: the nearer stop on either side cuts it.
    const sides = [room(sheet, c, -1), room(sheet, c, 1)].filter((x) => x !== null);
    const near = sides.toSorted((a, b) => a.width - b.width)[0];
    if (near === undefined || (n.least - own) / 2 <= near.width) return null;
    return { need: n.need - 2 * near.width, next: near.next };
  }
  const side = room(sheet, c, h === "right" ? -1 : 1);
  if (side === null || n.least <= own + side.width) return null;
  const isOwn = side.width > 0 && h !== "right" && isBeforeColumn(model, sheet, c);
  return { need: isOwn ? n.need : n.need - side.width, next: side.next };
}

export const cutOff = (model: WorkbookModel, sheet: SheetModel, c: CellModel): boolean =>
  cutOf(model, sheet, c) !== null;

export interface NarrowColumn {
  readonly col: number;
  /** Cells that show "###". */
  readonly cells: number;
  /** Text cells cut off by a filled neighbour. */
  readonly cut: number;
  /** Of those, the cells cut off by a filled cell past empty ones. */
  readonly further: number;
  readonly width: number;
  /** The width that shows them all, past the widest a write makes (widthFor) too: always more than `width`. */
  readonly needs: number;
  /** What measured the first text cut off, where the pack lacks its face. */
  readonly standIn: StandIn | null;
}

/** What a column's cells of one look have room for: a number that never shows "###", a text of so many ems. */
interface Room {
  readonly face: NearFace;
  readonly isPlainNumber: boolean;
  /** Ems of its face within which a text shows whole; null where its width hangs on more than its letters. */
  readonly ems: number | null;
}

/** The cells of a piece but those that plainly show whole: most of a list are told by their letters alone. */
function* wideIn(p: CellRows, model: WorkbookModel, sheet: SheetModel): Generator<CellModel> {
  const { columns: c, strings } = p;
  if (c === undefined || strings === undefined || p.cell === undefined) {
    for (const row of p.rowNumbers()) yield* p.row(row);
    return;
  }
  const rooms = once(model.styles, "rooms", [sheet.cols, sheet.defaultWidth], () => new Map<number, Room>());
  for (let n = 0; n < c.count; n++) {
    const holds = (c.kinds[n] ?? 0) & HOLDS_BITS;
    if (holds !== HOLDS.number && holds !== HOLDS.shared && holds !== HOLDS.text) continue;
    const [xf, col, v] = [c.xfs[n] ?? 0, c.cols[n] ?? 0, c.values[n] ?? 0];
    const key = xf * (MAX_COLS + 1) + col;
    let room = rooms.get(key);
    if (room === undefined) rooms.set(key, (room = roomOf(model, sheet, xf as XfIndex, col)));
    if (holds === HOLDS.number) {
      if (room.isPlainNumber) continue;
    } else if (room.ems !== null) {
      const text = holds === HOLDS.text ? c.texts[v] : strings.text(v);
      if (text === undefined || emsOf(text, room.face) <= room.ems) continue;
    }
    yield p.cell(n);
  }
}

/** Less than a pixel of any column: a text so near the edge is looked at like one past it. */
const EDGE = 0.01;
function roomOf(model: WorkbookModel, sheet: SheetModel, xf: XfIndex, col: number): Room {
  const cls = model.styles.classOf(xf);
  const kind = cls?.numberFormat.kind ?? "general";
  const font = cls?.font ?? PLAIN;
  const face = nearFace(font.name, font.bold, font.italic);
  const own = columnWidth(sheet, col) - (cls?.align.indent ?? 0) * INDENT_STEP;
  const code = model.styles.xf(xf)?.code ?? "General";
  const isTextAsIs = code === "General" || code === "@";
  return { face, isPlainNumber: kind === "general" || kind === "text", ems: isTextAsIs ? ((own - EDGE) * digitOf(model)) / (font.size * face.least) : null };
}

const narrow = new WeakMap<WorkbookModel, WeakMap<SheetModel, readonly NarrowColumn[]>>();

/** Each visible column with a cell that shows "###" or text cut off, left to right. A draft's model never changes, so
 * it is kept. */
export function narrowColumns(model: WorkbookModel, sheet: SheetModel): readonly NarrowColumn[] {
  const book = narrow.get(model) ?? new WeakMap<SheetModel, readonly NarrowColumn[]>();
  narrow.set(model, book);
  const hit = book.get(sheet);
  if (hit !== undefined) return hit;
  const found = new Map<
    number,
    { cells: number; cut: number; further: number; need: number; standIn: StandIn | null }
  >();
  for (const p of sheet.cells.parts)
    for (const c of wideIn(p, model, sheet)) {
      if (sheet.cols.get(c.at.col)?.hidden === true) continue;
      const hashes = showsHashes(model, sheet, c);
      const cut = hashes ? null : cutOf(model, sheet, c);
      if (!hashes && cut === null) continue;
      const need = cut?.need ?? cellNeed(model, sheet, c)?.need ?? 0;
      const was = found.get(c.at.col) ?? { cells: 0, cut: 0, further: 0, need: 0, standIn: null };
      found.set(c.at.col, {
        cells: was.cells + (hashes ? 1 : 0),
        cut: was.cut + (hashes ? 0 : 1),
        further: was.further + (cut?.next === false ? 1 : 0),
        need: Math.max(was.need, need),
        standIn: was.standIn ?? (cut === null ? null : standInOf(model, c.xf)),
      });
    }
  const out = [...found]
    .sort(([a], [b]) => a - b)
    .map(([col, f]) => ({
      col,
      cells: f.cells,
      cut: f.cut,
      further: f.further,
      width: columnWidth(sheet, col),
      needs: Math.ceil(f.need + MARGIN),
      standIn: f.standIn,
    }));
  book.set(sheet, out);
  return out;
}

/** A row's height in points for one line of text at a font size: 15 at Calibri 11, rounded up to Excel's 0.75 pt
 * step (inferred from Excel's row heights). */
export const lineHeight = (size: number): number => Math.ceil((size * 1.32) / 0.75) * 0.75;

/** The lines wrapped text takes in a cell `width` wide, in Excel's unit: it breaks at spaces and at line breaks, and a
 * word wider than the cell runs on to the next line. `scale` is the cell's font against the default font. */
export const wrappedLines = (text: string, width: number, scale: number): number =>
  brokenLines(text, width, (s) => textWidth(s) * scale);

function brokenLines(text: string, width: number, wide: (s: string) => number): number {
  const room = Math.max(1, width - PADDING);
  const space = wide(" ");
  let lines = 0;
  for (const para of text.split(/\r?\n/u)) {
    let used = 0;
    lines += 1;
    for (const word of para.split(" ")) {
      const w = wide(word);
      if (used > 0 && used + space + w > room) {
        lines += 1;
        used = 0;
      }
      used += (used > 0 ? space : 0) + w;
      for (; used > room; used -= room) lines += 1;
    }
  }
  return lines;
}

/** Digits a face's own measure of a wrapped line is counted wider by, as the program that draws it breaks it its own way. */
const LOOSE = 1.04;

/** The lines wrapped text may take in the cell's own face: at the most where the face and the count by character differ. */
export function mostLines(model: WorkbookModel, xf: XfIndex, text: string, width: number): number {
  const counted = wrappedLines(text, width, fontScale(model, xf));
  const own = (s: string): number => (textNeed(model, xf, s).need - PADDING) * LOOSE;
  return Math.max(counted, brokenLines(text, width, own));
}

/** Room a line that all but fits is given, so that a text counted at the fewest lines is one no program breaks into fewer. */
const TIGHT = 1.06;

/** The fewest lines a program that draws the cell's text wrapped in `width` may show it in. */
export function leastLines(model: WorkbookModel, xf: XfIndex, text: string, width: number): number {
  const counted = wrappedLines(text, width * TIGHT, fontScale(model, xf));
  return Math.min(counted, brokenLines(text, width * TIGHT, (s) => textNeed(model, xf, s).need - PADDING));
}

/** A cell's font against the sheet's default font, bold counted as wider. */
export function fontScale(model: WorkbookModel, xf: XfIndex): number {
  const cls = model.styles.classOf(xf);
  const base = model.styles.classOf(0 as XfIndex)?.font;
  const size =
    cls === undefined || base === undefined || base.size <= 0 ? 1 : cls.font.size / base.size;
  return size * (cls?.font.bold === true ? 1.1 : 1);
}
