// How wide a cell's shown value is against its column. Excel measures a column in digits of the default font, plus 5
// pixels of padding (5/7 of a digit at Calibri 11). A number or a date in a format other than General that is wider
// than its column shows "###"; General drops digits to fit, and text runs into the next cell, or is cut off where
// that cell holds something, as print shows it. A cell's text is measured with its face's advances from the font
// pack, in digits of the default font. For a face the pack lacks, the count inferred from Calibri's metrics: a
// character is one digit wide, a narrow one half, a capital 1.2 and M, W, m, w, @ and % 1.6, times the cell's font
// size over the default font's, and 1.1 when bold.
import type { XfIndex } from "@agentic-office/types";
import { packFace } from "../fit/fonts.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/model.ts";
import { isFilled, valueOf } from "./grid.ts";
import { shownText } from "./shown.ts";

export const PADDING: number = 5 / 7;
/** The widest column a write makes, and the one margin it leaves past the widest value. */
export const MAX_WIDTH = 60;
const MARGIN = 1;
const NARROW = new Set(" .,:;'!|()[]{}/-ilIjft");
const WIDE = new Set("MWmw@%");

export function textWidth(text: string): number {
  let w = 0;
  for (const ch of text)
    w += NARROW.has(ch) ? 0.5 : WIDE.has(ch) ? 1.6 : ch >= "A" && ch <= "Z" ? 1.2 : 1;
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

export interface CellNeed {
  /** The column width the shown value needs, padding included. */
  readonly need: number;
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
  const kind = cls?.numberFormat.kind ?? "general";
  return {
    need: (drawnWidth(model, c.xf, text) ?? textWidth(text) * fontScale(model, c.xf)) + PADDING,
    hashes: v.kind === "number" && kind !== "general" && kind !== "text",
  };
}

/** A text's width in digits of the default font, drawn in its cell's face; null when the pack lacks either face. */
function drawnWidth(model: WorkbookModel, xf: XfIndex, text: string): number | null {
  const font = model.styles.classOf(xf)?.font;
  const base = model.styles.classOf(0 as XfIndex)?.font;
  if (font === undefined || base === undefined) return null;
  const face = packFace(font.name, font.bold, font.italic)?.metrics;
  const digits = packFace(base.name, false, false)?.metrics;
  const zero = digits?.advance(48) ?? null;
  if (face === undefined || digits === undefined || zero === null || zero <= 0) return null;
  let units = 0;
  for (const ch of text) units += face.advance(ch.codePointAt(0) ?? 32) ?? face.advance(48) ?? 0;
  return ((units / face.unitsPerEm) * font.size) / ((zero / digits.unitsPerEm) * base.size);
}

/** The cell shows "###" at its column's width now. */
export function showsHashes(model: WorkbookModel, sheet: SheetModel, c: CellModel): boolean {
  const n = cellNeed(model, sheet, c);
  return n !== null && n.hashes && n.need > columnWidth(sheet, c.at.col);
}

/** Text wider than its column that runs into a neighbour holding something: right of it, left when it is right
 * aligned, either side when centred. Print cuts it off there. */
export function cutOff(model: WorkbookModel, sheet: SheetModel, c: CellModel): boolean {
  const n = cellNeed(model, sheet, c);
  if (n === null || valueOf(c)?.kind !== "text" || n.need <= columnWidth(sheet, c.at.col))
    return false;
  const h = model.styles.classOf(c.xf)?.align.horizontal ?? null;
  const left = isFilled(sheet.cells.get(c.at.row, c.at.col - 1));
  const right = isFilled(sheet.cells.get(c.at.row, c.at.col + 1));
  return h === "right" ? left : h === "center" || h === "centerContinuous" ? left || right : right;
}

export interface NarrowColumn {
  readonly col: number;
  /** Cells that show "###". */
  readonly cells: number;
  /** Text cells cut off by a filled neighbour. */
  readonly cut: number;
  readonly width: number;
  /** The width that shows them all, past the widest a write makes (widthFor) too: always more than `width`. */
  readonly needs: number;
}

const narrow = new WeakMap<WorkbookModel, WeakMap<SheetModel, readonly NarrowColumn[]>>();

/** Each visible column with a cell that shows "###" or text cut off, left to right. A draft's model never changes, so
 * it is kept. */
export function narrowColumns(model: WorkbookModel, sheet: SheetModel): readonly NarrowColumn[] {
  const book = narrow.get(model) ?? new WeakMap<SheetModel, readonly NarrowColumn[]>();
  narrow.set(model, book);
  const hit = book.get(sheet);
  if (hit !== undefined) return hit;
  const found = new Map<number, { cells: number; cut: number; need: number }>();
  for (const row of sheet.cells.rowNumbers())
    for (const c of sheet.cells.row(row)) {
      if (sheet.cols.get(c.at.col)?.hidden === true) continue;
      const hashes = showsHashes(model, sheet, c);
      if (!hashes && !cutOff(model, sheet, c)) continue;
      const need = cellNeed(model, sheet, c)?.need ?? 0;
      const was = found.get(c.at.col) ?? { cells: 0, cut: 0, need: 0 };
      found.set(c.at.col, {
        cells: was.cells + (hashes ? 1 : 0),
        cut: was.cut + (hashes ? 0 : 1),
        need: Math.max(was.need, need),
      });
    }
  const out = [...found]
    .sort(([a], [b]) => a - b)
    .map(([col, f]) => ({
      col,
      cells: f.cells,
      cut: f.cut,
      width: columnWidth(sheet, col),
      needs: Math.ceil(f.need + MARGIN),
    }));
  book.set(sheet, out);
  return out;
}

/** A row's height in points for one line of text at a font size: 15 at Calibri 11, rounded up to Excel's 0.75 pt
 * step (inferred from Excel's row heights). */
export const lineHeight = (size: number): number => Math.ceil((size * 1.32) / 0.75) * 0.75;

/** The lines wrapped text takes in a cell `width` wide, in Excel's unit: it breaks at spaces and at line breaks, and a
 * word wider than the cell runs on to the next line. `scale` is the cell's font against the default font. */
export function wrappedLines(text: string, width: number, scale: number): number {
  const room = Math.max(1, width - PADDING);
  const space = textWidth(" ") * scale;
  let lines = 0;
  for (const para of text.split(/\r?\n/u)) {
    let used = 0;
    lines += 1;
    for (const word of para.split(" ")) {
      const w = textWidth(word) * scale;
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

/** A cell's font against the sheet's default font, bold counted as wider. */
export function fontScale(model: WorkbookModel, xf: XfIndex): number {
  const cls = model.styles.classOf(xf);
  const base = model.styles.classOf(0 as XfIndex)?.font;
  const size =
    cls === undefined || base === undefined || base.size <= 0 ? 1 : cls.font.size / base.size;
  return size * (cls?.font.bold === true ? 1.1 : 1);
}
