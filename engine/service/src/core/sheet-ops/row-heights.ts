// The rows a batch leaves too low for their wrapped text, made taller: text it wrote or recalculated, and text of a
// column it makes narrower. A row nobody touched keeps its height.
import type { CellAt, RangeAt, SheetKey, XfIndex } from "@agentic-office/types";
import { tokenizeFormula } from "../formula/index.ts";
import { shownText } from "../regions/shown.ts";
import { columnWidth, INDENT_STEP, lineHeight, mostLines } from "../regions/widths.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/index.ts";
import { sheetOf } from "./context.ts";
import type { ColumnChange } from "./layout.ts";

/**
 * A row a batch heightens so wrapped text it changed shows whole; from: its height, null for the sheet's default.
 * custom: a merged block's text needs it, so it is stored as set by hand, as Excel's own fit of a row leaves merged
 * cells out and would set it back to one line.
 */
export interface RowChange {
  readonly row: number;
  readonly from: number | null;
  readonly to: number;
  readonly custom: boolean;
  /** The batch asks for it: the height it names, or one that fits the row's text. */
  readonly by?: "set" | "fit";
}
/** Excel's tallest row, in points. */
export const MAX_HEIGHT = 409;

/**
 * Lines of wrapped text that a row ao sizes gets one line more for: Excel and LibreOffice break and space lines each in
 * its own way, and over a tall cell the difference comes to the last line, which the one cuts off and the other shows.
 */
const LINES_A_SPARE = 5;
/** What merged columns have for a line of their digits' widths where columns print narrowest, as cut-merge.ts reckons. */
const MERGED = 0.98;

/** The width a cell's text wraps in, less its indent: its merge's columns when it anchors a merge, else its own, each
 * at the width the batch gives it. */
export function wrapWidth(
  sheet: SheetModel,
  c: CellModel,
  indent: number,
  widths: ReadonlyMap<number, ColumnChange> | undefined,
): number {
  const m = mergeAt(sheet, c.at);
  let w = 0;
  for (let col = c.at.col; col <= (m?.right ?? c.at.col); col++)
    w += widths?.get(col)?.to ?? columnWidth(sheet, col);
  return (m !== undefined && m.right > m.left ? w * MERGED : w) - indent * INDENT_STEP;
}

/** The text of a formula Excel computes when it opens the file, as far as its own pieces tell: the strings of a &
 * chain, each other piece counted as 8 digits. Null for a formula of another shape, or one with a value here. */
function pendingText(c: CellModel): string | null {
  if (c.formula == null || c.cached !== null) return null;
  const t = tokenizeFormula(c.formula.stored);
  if (!t.ok) return null;
  const parts: string[] = [];
  let depth = 0;
  for (const k of t.tokens.list) {
    const text = t.tokens.text.slice(k.start, k.end);
    if (k.kind === "close") depth--;
    else if (depth === 0 && k.kind === "string")
      parts.push(text.slice(1, -1).replaceAll('""', '"'));
    else if (depth === 0 && (k.kind === "func" || k.kind === "ref")) parts.push("00000000");
    else if (depth === 0 && k.kind === "op" && text !== "&") return null;
    if (k.kind === "open") depth++;
  }
  return parts.length > 1 ? parts.join("") : null;
}

const mergeAt = (sheet: SheetModel, at: CellAt): RangeAt | undefined =>
  sheet.merges.find((m) => m.top === at.row && m.left === at.col);

interface HeightNeed {
  /** What the text's lines take, as a program that draws them close may show them. */
  readonly least: number;
  /** The height a row is given for them, its spare lines with them. */
  readonly given: number;
}

/** One line's height: the sheet's own row height, which Excel measured, where the cell is in the workbook's font. */
export function linePoints(model: WorkbookModel, sheet: SheetModel, font: { readonly name: string; readonly size: number }): number {
  const base = model.styles.classOf(0 as XfIndex)?.font;
  const own = base?.name === font.name && base.size === font.size ? (sheet.defaultHeight ?? 0) : 0;
  // A default height far over a line's is one the sheet's rows were given, not the font's.
  return own <= font.size * 2 ? Math.max(own, lineHeight(font.size)) : lineHeight(font.size);
}

/** The height a wrapped cell's text needs; null for a cell that does not wrap, is empty or sits in a hidden row. */
export function heightNeed(
  model: WorkbookModel,
  sheet: SheetModel,
  c: CellModel,
  widths: ReadonlyMap<SheetKey, ReadonlyMap<number, ColumnChange>>,
): HeightNeed | null {
  return model.styles.classOf(c.xf)?.align.wrap === true ? wrappedNeed(model, sheet, c, widths) : null;
}

/** The same of a cell as it would be wrapped. */
export function wrappedNeed(
  model: WorkbookModel,
  sheet: SheetModel,
  c: CellModel,
  widths: Parameters<typeof heightNeed>[3],
): HeightNeed | null {
  const cls = model.styles.classOf(c.xf);
  if (cls === undefined || sheet.rows.get(c.at.row)?.hidden === true) return null;
  const text = pendingText(c) ?? shownText(c, model).shown;
  if (text.trim() === "") return null;
  const width = wrapWidth(sheet, c, cls.align.indent, widths.get(sheet.key));
  const lines = mostLines(model, c.xf, text, width);
  const line = linePoints(model, sheet, cls.font);
  return { least: lines * line, given: (lines + Math.floor(lines / LINES_A_SPARE)) * line };
}

/** Each row where wrapped text the batch wrote or recalculated needs more lines than the row's height shows,
 * heightened to show them; for a merge over several rows, the last of them. Excel fits a row with no customHeight again
 * when it opens the file, leaving merged cells out, so a merged block's row stored with no customHeight draws at one
 * line's height. */
export function heightened(
  model: WorkbookModel,
  shown: readonly CellAt[],
  widths: ReadonlyMap<SheetKey, ReadonlyMap<number, ColumnChange>>,
): Map<SheetKey, Map<number, RowChange>> {
  const out = new Map<SheetKey, Map<number, RowChange>>();
  const base = model.styles.classOf(0 as XfIndex)?.font.size ?? 11;
  for (const at of shown) {
    const sheet = sheetOf(model, at.sheet);
    const c = sheet?.cells.get(at.row, at.col);
    const need =
      sheet === undefined || c === undefined ? null : heightNeed(model, sheet, c, widths);
    if (sheet === undefined || need === null) continue;
    const rows = out.get(sheet.key) ?? new Map<number, RowChange>();
    const merge = mergeAt(sheet, at);
    const usual = Math.max(lineHeight(base), sheet.defaultHeight ?? 0);
    const height = (row: number): number =>
      sheet.rows.get(row)?.hidden === true ? 0 : (rows.get(row)?.to ?? sheet.rows.get(row)?.size ?? usual);
    const row = merge?.bottom ?? at.row;
    let above = 0;
    for (let r = at.row; r < row; r++) above += height(r);
    const had = rows.get(row);
    if (need.least <= above + height(row)) {
      if (merge !== undefined && had !== undefined) rows.set(row, { ...had, custom: true });
      continue;
    }
    const from = sheet.rows.get(row)?.size ?? null;
    const to = Math.min(MAX_HEIGHT, need.given - above);
    if (to <= height(row)) continue;
    rows.set(row, { row, from, to, custom: merge !== undefined || had?.custom === true });
    out.set(sheet.key, rows);
  }
  return out;
}

/**
 * The wrapped cells of the columns the batch makes narrower, whose rows may now be too low for them: of rows with a
 * height stored, as a program sizes the rest itself when it opens the file. A height by hand that cut the cell's text
 * at the column's old width is someone's choice, and its row is left.
 */
export function rewrapped(
  model: WorkbookModel,
  widths: ReadonlyMap<SheetKey, ReadonlyMap<number, ColumnChange>>,
): CellAt[] {
  const out: CellAt[] = [];
  for (const [key, cols] of widths) {
    const sheet = sheetOf(model, key);
    const less = [...cols.values()].filter((c) => c.to < c.from).map((c) => c.col);
    if (sheet === undefined || less.length === 0) continue;
    const across = sheet.merges.filter((m) => m.top === m.bottom && less.some((col) => m.left < col && col <= m.right));
    const anchors = new Set(across.map((m) => `${m.top}:${m.left}`));
    for (const row of sheet.cells.rowNumbers()) {
      const line = sheet.rows.get(row);
      if (line?.size == null) continue;
      for (const c of sheet.cells.row(row)) {
        if (!less.includes(c.at.col) && !anchors.has(`${row}:${c.at.col}`)) continue;
        const cut = sheet.heightsByHand.has(row) && (heightNeed(model, sheet, c, new Map())?.least ?? 0) > line.size;
        if (!cut) out.push(c.at);
      }
    }
  }
  return out;
}
