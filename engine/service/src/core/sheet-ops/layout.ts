// The layout a batch leaves: the column widths and frozen panes its format ops set, and each column where a cell the
// batch changed would show "###", or text it changed is cut off by a filled neighbour, widened to show it up to
// MAX_WIDTH; text only where the host widens it. A width the call names wins over the widening, which only ever widens.
// A row whose wrapped text the batch changed needs more lines than its height shows is heightened.
import type {
  CellAt,
  ColumnWidth,
  FreezePanes,
  PrintSetup,
  RangeAt,
  SheetKey,
  XfIndex,
} from "@agentic-office/types";
import { tokenizeFormula } from "../formula/index.ts";
import { newPaper } from "../printing/index.ts";
import { isFilled, valueOf } from "../regions/grid.ts";
import { shownText } from "../regions/shown.ts";
import {
  cellNeed,
  columnWidth,
  MAX_WIDTH,
  cutOf,
  fontScale,
  INDENT_STEP,
  lineHeight,
  showsHashes,
  widthFor,
  wrappedLines,
} from "../regions/widths.ts";
import { fitsPages, type CellModel, type PrintFacts, type SheetModel, type WorkbookModel } from "../sml/index.ts";

/** shown: so a number or date shows, not ###; text: so text is not cut off. */
export type WidthWhy = "set" | "fit" | "shown" | "text";
export interface ColumnChange {
  readonly col: number;
  readonly from: number;
  readonly to: number;
  readonly why: WidthWhy;
}
export interface Panes {
  readonly rows: number;
  readonly cols: number;
}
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
}
export interface SheetLayoutPlan {
  readonly sheet: SheetKey;
  readonly widths: readonly ColumnChange[];
  readonly heights?: readonly RowChange[];
  /** Set when an op froze or unfroze the sheet's panes and they differ from before; null is not frozen. */
  readonly frozen?: { readonly from: Panes | null; readonly to: Panes | null };
  /**
   * Set when an op changed how the sheet prints. paperChosen: a sheet filled from nothing for which no one named a paper;
   * rowsChosen: the header such a sheet repeats, where its set-up names no rows.
   */
  readonly print?: {
    readonly from: PrintFacts;
    readonly to: PrintFacts;
    readonly paperChosen?: true;
    readonly rowsChosen?: true;
  };
}
export interface LayoutAsk {
  /** Each width target, at its place after the batch's line ops. */
  readonly widths: readonly { readonly range: RangeAt; readonly width: ColumnWidth }[];
  readonly freezes: readonly FreezePanes[];
  readonly prints: readonly PrintSetup[];
  /** The cells the batch wrote, filled or recalculated, where the batch leaves them. */
  readonly shown: readonly CellAt[];
  /** false: text cut off by a neighbour leaves its column as it is (DocPolicy.widenCutText). Absent: widened. */
  readonly widenText?: boolean;
  /** The sheets the turn fills from nothing, whose paper is still to choose. Absent: none. */
  readonly fresh?: (sheet: SheetKey) => boolean;
}

const sheetOf = (m: WorkbookModel, k: SheetKey): SheetModel | undefined =>
  m.sheets.find((s) => s.key === k);

/** Text alone in its row, a title or a note line, runs across the empty cells beside it: fit leaves it out. */
function lone(sheet: SheetModel, c: CellModel): boolean {
  return valueOf(c)?.kind === "text" && sheet.cells.row(c.at.row).filter(isFilled).length === 1;
}

/**
 * The width that shows every value and header of the range's column `col`, up to MAX_WIDTH; null when it holds none.
 * Where a value needs more, a column already wider than MAX_WIDTH keeps its width, or the width that shows them all
 * when that is less: a fit never cuts off more of a value than the column did.
 */
function fitted(model: WorkbookModel, sheet: SheetModel, r: RangeAt, col: number): number | null {
  let need = 0;
  for (const row of sheet.cells.rowNumbers()) {
    if (row < r.top || row > r.bottom) continue;
    const c = sheet.cells.get(row, col);
    if (c === undefined || lone(sheet, c)) continue;
    need = Math.max(need, cellNeed(model, sheet, c)?.need ?? 0);
  }
  if (need === 0) return null;
  const all = widthFor(need, Infinity);
  return all <= MAX_WIDTH ? all : Math.max(MAX_WIDTH, Math.min(columnWidth(sheet, col), all));
}

const panesOf = (f: SheetModel["frozen"]): Panes | null =>
  f === null || (f.rows === 0 && f.cols === 0) ? null : f;
const samePanes = (a: Panes | null, b: Panes | null): boolean =>
  (a === null && b === null) ||
  (a !== null && b !== null && a.rows === b.rows && a.cols === b.cols);

/** The widths each sheet's columns take, by why, before the widening. */
function asked(model: WorkbookModel, ask: LayoutAsk): Map<SheetKey, Map<number, ColumnChange>> {
  const out = new Map<SheetKey, Map<number, ColumnChange>>();
  for (const t of ask.widths) {
    const sheet = sheetOf(model, t.range.sheet);
    if (sheet === undefined) continue;
    const cols = out.get(sheet.key) ?? new Map<number, ColumnChange>();
    out.set(sheet.key, cols);
    for (let col = t.range.left; col <= t.range.right; col++) {
      const to = t.width === "fit" ? fitted(model, sheet, t.range, col) : t.width;
      const from = columnWidth(sheet, col);
      if (to !== null) cols.set(col, { col, from, to, why: t.width === "fit" ? "fit" : "set" });
    }
  }
  return out;
}

export const samePrint = (a: PrintFacts, b: PrintFacts): boolean =>
  a.fitWidth === b.fitWidth &&
  a.landscape === b.landscape &&
  JSON.stringify(a.page) === JSON.stringify(b.page) &&
  JSON.stringify(a.titleRows) === JSON.stringify(b.titleRows) &&
  JSON.stringify(a.titleCols) === JSON.stringify(b.titleCols);

/**
 * A set-up as its sheet reads once it is written: a sheet fitted to pages has no scale of its own, and a header or a
 * footer of the first page or of even pages has an empty one beside it where none is set.
 */
function settled(p: PrintFacts): PrintFacts {
  const g = p.page;
  const pair = (a: string | null, b: string | null): string | null => (a === null && b !== null ? "" : a);
  const page = {
    ...g,
    scale: fitsPages(p) ? null : g.scale,
    firstHeader: pair(g.firstHeader, g.firstFooter),
    firstFooter: pair(g.firstFooter, g.firstHeader),
    evenHeader: pair(g.evenHeader, g.evenFooter),
    evenFooter: pair(g.evenFooter, g.evenHeader),
  };
  return { ...p, page };
}

/** The book with each sheet on the paper the batch names for it, which the sheets it names none for go by. */
function onPapers(model: WorkbookModel, prints: readonly PrintSetup[]): WorkbookModel {
  const named = new Map(prints.map((p) => [p.sheet, p.page?.paper ?? null]));
  const sheets = model.sheets.map((s): SheetModel => {
    const size = named.get(s.key) ?? null;
    return size === null ? s : { ...s, paper: { ...s.paper, size, fixed: true } };
  });
  return { ...model, sheets };
}

/** Each sheet whose print set-up an op changes, from what it has to what it will have. */
function printPlans(
  model: WorkbookModel,
  { prints, fresh }: LayoutAsk,
): Map<SheetKey, SheetLayoutPlan["print"]> {
  const out = new Map<SheetKey, SheetLayoutPlan["print"]>();
  const book = onPapers(model, prints);
  for (const p of prints) {
    const sheet = sheetOf(model, p.sheet);
    if (sheet === undefined) continue;
    const from = sheet.print;
    const was = out.get(p.sheet)?.to ?? from;
    const to = settled({
      titleRows: p.titleRows === undefined ? was.titleRows : p.titleRows,
      titleCols: p.titleCols === undefined ? was.titleCols : p.titleCols,
      fitWidth: p.fitWidth ?? was.fitWidth,
      landscape: p.landscape ?? was.landscape,
      page: { ...was.page, ...p.page },
    });
    const paper = to.page.paper ?? newPaper(book, sheet, fresh);
    const chosen = fresh?.(p.sheet) === true && sheetOf(book, p.sheet)?.paper.fixed === false;
    if (samePrint(from, to)) out.delete(p.sheet);
    else
      out.set(p.sheet, {
        from,
        to: { ...to, page: { ...to.page, paper } },
        ...(chosen ? { paperChosen: true } : {}),
      });
  }
  return out;
}

/** Each column where a cell the batch changed shows "###" or text cut off, widened; a named width left as named. */
function widened(
  model: WorkbookModel,
  ask: LayoutAsk,
  widths: Map<SheetKey, Map<number, ColumnChange>>,
): void {
  const text = ask.widenText !== false;
  for (const at of ask.shown) {
    const sheet = sheetOf(model, at.sheet);
    const c = sheet?.cells.get(at.row, at.col);
    if (sheet === undefined || c === undefined) continue;
    const was = widths.get(sheet.key)?.get(at.col);
    if (was?.why === "set" || was?.why === "fit") continue;
    const cut = text ? cutOf(model, sheet, c) : null;
    const why = showsHashes(model, sheet, c) ? "shown" : cut !== null ? "text" : null;
    if (why === null) continue;
    const cols = widths.get(sheet.key) ?? new Map<number, ColumnChange>();
    widths.set(sheet.key, cols);
    const from = columnWidth(sheet, at.col);
    // Text that runs over empty cells needs its column only as wide as what they leave.
    const need = (why === "text" ? cut?.need : null) ?? cellNeed(model, sheet, c)?.need ?? 0;
    const to = widthFor(need);
    if (to > from && (was === undefined || to > was.to))
      cols.set(at.col, { col: at.col, from, to, why });
  }
}

/** Excel's tallest row, in points. */
const MAX_HEIGHT = 409;

/** The width a cell's text wraps in, less its indent: its merge's columns when it anchors a merge across columns, else
 * its own, each at the width the batch gives it. Null for a merge over several rows, whose height Excel shares out (inferred). */
function wrapWidth(
  sheet: SheetModel,
  c: CellModel,
  indent: number,
  widths: ReadonlyMap<number, ColumnChange> | undefined,
): number | null {
  const m = sheet.merges.find((x) => x.top === c.at.row && x.left === c.at.col);
  if (m !== undefined && m.bottom > m.top) return null;
  let w = 0;
  for (let col = c.at.col; col <= (m?.right ?? c.at.col); col++)
    w += widths?.get(col)?.to ?? columnWidth(sheet, col);
  return w - indent * INDENT_STEP;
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

/** The height a wrapped cell's text needs, at most Excel's tallest row; null for a cell that does not wrap, is empty,
 * sits in a hidden row, or anchors a merge over several rows. */
function heightNeed(
  model: WorkbookModel,
  sheet: SheetModel,
  c: CellModel,
  widths: ReadonlyMap<SheetKey, ReadonlyMap<number, ColumnChange>>,
): number | null {
  const cls = model.styles.classOf(c.xf);
  if (cls?.align.wrap !== true || sheet.rows.get(c.at.row)?.hidden === true) return null;
  const text = pendingText(c) ?? shownText(c, model).shown;
  const width = text.trim() === "" ? null : wrapWidth(sheet, c, cls.align.indent, widths.get(sheet.key));
  if (width === null) return null;
  const lines = wrappedLines(text, width, fontScale(model, c.xf));
  return Math.min(MAX_HEIGHT, lines * lineHeight(cls.font.size));
}

/** Each row where wrapped text the batch wrote or recalculated needs more lines than the row's height shows,
 * heightened to show them. Excel fits a row with no customHeight again when it opens the file, leaving merged cells
 * out, so a merged block's row stored with no customHeight draws at one line's height. */
function heightened(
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
    const from = sheet.rows.get(at.row)?.size ?? null;
    const rows = out.get(sheet.key) ?? new Map<number, RowChange>();
    const had = rows.get(at.row);
    const was = had?.to ?? from ?? lineHeight(base);
    const merged = sheet.merges.some((m) => m.top === at.row && m.left === at.col);
    if (need <= was) {
      if (merged && had !== undefined) rows.set(at.row, { ...had, custom: true });
      continue;
    }
    rows.set(at.row, { row: at.row, from, to: need, custom: merged || had?.custom === true });
    out.set(sheet.key, rows);
  }
  return out;
}

/**
 * The wrapped cells of the columns the batch makes narrower, whose rows may now be too low for them: of rows with a
 * height stored, as a program sizes the rest itself when it opens the file. A height by hand that cut the cell's text
 * at the column's old width is someone's choice, and its row is left.
 */
function rewrapped(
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
        const cut = sheet.heightsByHand.has(row) && (heightNeed(model, sheet, c, new Map()) ?? 0) > line.size;
        if (!cut) out.push(c.at);
      }
    }
  }
  return out;
}

export function planLayout(model: WorkbookModel, ask: LayoutAsk): SheetLayoutPlan[] {
  const widths = asked(model, ask);
  widened(model, ask, widths);
  const heights = heightened(model, [...ask.shown, ...rewrapped(model, widths)], widths);
  const frozen = new Map<SheetKey, SheetLayoutPlan["frozen"]>();
  for (const f of ask.freezes) {
    const from = panesOf(sheetOf(model, f.sheet)?.frozen ?? null);
    const to = f.rows === 0 && f.cols === 0 ? null : { rows: f.rows, cols: f.cols };
    if (!samePanes(from, to)) frozen.set(f.sheet, { from, to });
    else frozen.delete(f.sheet);
  }
  const prints = printPlans(model, ask);
  const keys = new Set([...widths.keys(), ...heights.keys(), ...frozen.keys(), ...prints.keys()]);
  return [...keys].flatMap((sheet): SheetLayoutPlan[] => {
    const cols = [...(widths.get(sheet)?.values() ?? [])]
      .filter((c) => c.to !== c.from)
      .sort((a, b) => a.col - b.col);
    const rows = [...(heights.get(sheet)?.values() ?? [])].sort((a, b) => a.row - b.row);
    const f = frozen.get(sheet);
    const p = prints.get(sheet);
    if (cols.length === 0 && rows.length === 0 && f === undefined && p === undefined) return [];
    return [
      {
        sheet,
        widths: cols,
        ...(rows.length === 0 ? {} : { heights: rows }),
        ...(f === undefined ? {} : { frozen: f }),
        ...(p === undefined ? {} : { print: p }),
      },
    ];
  });
}
