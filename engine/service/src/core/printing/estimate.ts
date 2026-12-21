// How a sheet prints in Excel, known without drawing it: the columns each page across holds, the scale a one-page-wide
// set-up comes to, the pages down, and the pages each chart spans. Measured against Excel 16 on a Mac: a column w wide
// prints trunc(8w + 0.5) pixels at 96 to the inch, since a Calibri 11 digit is 8 pixels there (Excel on Windows takes
// 7, so it fits about 1/8 more); text that runs from its cell over empty ones widens the print as far as it runs,
// measured with Calibri's advances; one page wide is the whole percent that fits; the paper is Letter unless the sheet
// names another.
import { MAX_COLS, type CellAt } from "@agentic-office/types";
import { packFace } from "../fit/fonts.ts";
import { shownText } from "../regions/shown.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/index.ts";

/** Points, portrait, by ECMA-376 Part 1 18.3.1.63's paperSize. */
const PAPERS: Readonly<
  Record<number, { readonly name: string; readonly w: number; readonly h: number }>
> = {
  1: { name: "Letter", w: 612, h: 792 },
  3: { name: "Tabloid", w: 792, h: 1224 },
  5: { name: "Legal", w: 612, h: 1008 },
  8: { name: "A3", w: 841.9, h: 1190.6 },
  9: { name: "A4", w: 595.3, h: 841.9 },
  11: { name: "A5", w: 419.5, h: 595.3 },
};
const LETTER = { name: "Letter", w: 612, h: 792 };
const DIGIT_PX = 8;
/**
 * Excel on Windows' Calibri 11 digit, and about LibreOffice's: a sheet set one page wide shrinks less there, so its
 * rows print taller and can take a page more down.
 */
export const NARROW_DIGIT_PX = 7;
const PT_PER_PX = 0.75;
/** Room Excel leaves around a cell's text, in points (fitted to the scales Excel prints at). */
const TEXT_PAD = 2;
/** A row prints 19 of the 20 pixels it shows (15 points prints 14.25). */
const ROW_SHARE = 0.95;
const ROW_PT = 15;

export interface PrintEstimate {
  readonly paper: string;
  readonly landscape: boolean;
  readonly fitWidth: boolean;
  /** Percent: 100, or the whole percent one page wide comes to. */
  readonly scale: number;
  /** The columns of each page across, first to last. */
  readonly across: readonly { readonly first: number; readonly last: number }[];
  /** Pages down, at the rows' heights; about, as a wrapped row's height is Excel's to set. */
  readonly down: number;
  /**
   * A sheet set one page wide that prints more pages down where columns print narrower (Excel for Windows,
   * LibreOffice) is estimated so, and this is Excel for Mac's scale and pages down; absent where they agree.
   */
  readonly mac?: { readonly scale: number; readonly down: number };
  /** The rows of each page down, first to last; a later page prints the repeated rows above its own. */
  readonly rowsDown: readonly { readonly first: number; readonly last: number }[];
  /** Rows on the last page down, and the last row printed. */
  readonly lastRows: number;
  readonly bottom: number;
  /**
   * The first of the rows at the end that print but show nothing, and the first page down that holds only such
   * rows; null when the last page shows something.
   */
  readonly blank: { readonly first: number; readonly page: number } | null;
  /**
   * The text that runs furthest past the last column holding a value, the column it reaches, and the last column
   * printed were it in its cell.
   */
  readonly spill: { readonly at: CellAt; readonly to: number; readonly within: number } | null;
  /**
   * Pages across and the scale were no text to run past its cell, as wrapped text prints: `across`'s length and
   * `scale` where spill is null.
   */
  readonly bare: { readonly wide: number; readonly scale: number };
  readonly charts: readonly {
    readonly chart: number;
    readonly title: string | null;
    readonly at: {
      readonly left: number;
      readonly right: number;
      readonly top: number;
      readonly bottom: number;
    };
    readonly pages: readonly number[];
    /** The pages down its rows print on, first to last. */
    readonly down: readonly number[];
  }[];
}

export const columnPoints = (
  sheet: SheetModel,
  col: number,
  digit: number = DIGIT_PX,
): number => {
  const c = sheet.cols.get(col);
  if (c?.hidden === true) return 0;
  const w = c?.size ?? sheet.defaultWidth;
  return Math.trunc(((256 * w + Math.trunc(128 / digit)) / 256) * digit) * PT_PER_PX;
};

/** A text's width in points in its cell's font, with Calibri's advances for a face the pack lacks. */
export function textPoints(model: WorkbookModel, c: CellModel, text: string): number {
  const font = model.styles.classOf(c.xf)?.font;
  const face = packFace(font?.name ?? "Calibri", font?.bold ?? false, font?.italic ?? false);
  const m = (face ?? packFace("Calibri", false, false))?.metrics;
  if (m === undefined) return 0;
  let units = 0;
  for (const ch of text) units += m.advance(ch.codePointAt(0) ?? 32) ?? m.advance(48) ?? 0;
  return (units / m.unitsPerEm) * (font?.size ?? 11) + TEXT_PAD;
}

/** Whether a cell holds something: a value or a formula, its own or a spill's. */
export const holds = (c: CellModel | undefined): boolean =>
  c !== undefined && (c.input.kind !== "empty" || c.cached !== null);

/** The last row up to `bottom` that prints something: a cell's shown text, fill or border, a merge or a chart. A
 * formula that gives "" prints nothing, though it sets how far the sheet prints; one with no value yet is counted as
 * printing, as Excel computes it when it opens the file; a recalculation cut off by its deadline can leave a list's
 * formulas so. 0 for none. */
function lastShown(model: WorkbookModel, sheet: SheetModel, bottom: number): number {
  let last = 0;
  const shows = (c: CellModel): boolean => {
    if (c.input.kind === "formula" && c.cached === null) return true;
    const cls = model.styles.classOf(c.xf);
    return cls?.fill != null || cls?.border === true || shownText(c, model).shown.trim() !== "";
  };
  for (const r of sheet.cells.rowNumbers())
    if (r <= bottom && r > last && sheet.cells.row(r).some(shows)) last = r;
  for (const m of sheet.merges)
    if (m.top <= bottom) last = Math.max(last, Math.min(m.bottom, bottom));
  for (const ch of sheet.charts)
    if (ch.at !== null && ch.at.top <= bottom)
      last = Math.max(last, Math.min(ch.at.bottom, bottom));
  return last;
}

/** How far right an unwrapped text runs over the empty cells after it; its own column when it does not. */
function runsTo(model: WorkbookModel, sheet: SheetModel, c: CellModel): number {
  const cls = model.styles.classOf(c.xf);
  const align = cls?.align.horizontal ?? null;
  if (cls?.align.wrap === true || (align !== null && align !== "left" && align !== "general"))
    return c.at.col;
  if (c.input.kind !== "text" && c.cached?.kind !== "text") return c.at.col;
  if (
    sheet.merges.some(
      (m) => c.at.row >= m.top && c.at.row <= m.bottom && c.at.col >= m.left && c.at.col <= m.right,
    )
  )
    return c.at.col;
  const need = textPoints(model, c, shownText(c, model).shown);
  let col = c.at.col;
  let have = columnPoints(sheet, col);
  while (have < need && col < MAX_COLS && !holds(sheet.cells.get(c.at.row, col + 1)))
    have += columnPoints(sheet, ++col);
  return col;
}

/** A page's rows, first to last. */
interface Span {
  first: number;
  last: number;
}

interface Extent {
  /** The first column printed: 1, or a print area's left. */
  readonly left: number;
  readonly right: number;
  /** The last column printed if no text ran past its cell. */
  readonly bare: number;
  readonly bottom: number;
  readonly spill: PrintEstimate["spill"];
}

/** The sheet's own print area (_xlnm.Print_Area), when it names one range; Excel prints only that. */
function printArea(model: WorkbookModel, sheet: SheetModel): Extent | null {
  const name = model.names.find((n) => n.builtin === "print_area" && n.scope === sheet.key);
  const ref = name?.refs.length === 1 ? name.refs[0] : undefined;
  if (ref === undefined || (ref.kind !== "range" && ref.kind !== "cell")) return null;
  const { left, right, bottom } = ref.range;
  return { left, right, bare: right, bottom, spill: null };
}

/** The last column and row printed: cells, merges and charts, and text as far as it runs; a print area wins. */
function extentOf(model: WorkbookModel, sheet: SheetModel): Extent {
  const area = printArea(model, sheet);
  if (area !== null) return area;
  let right = 1;
  let bottom = 1;
  let valued = 1;
  let spill: { readonly at: CellAt; readonly to: number } | null = null;
  for (const r of sheet.cells.rowNumbers())
    for (const c of sheet.cells.row(r)) {
      right = Math.max(right, c.at.col);
      bottom = Math.max(bottom, r);
      if (!holds(c)) continue;
      valued = Math.max(valued, c.at.col);
      const to = runsTo(model, sheet, c);
      if (to > (spill?.to ?? c.at.col)) spill = { at: c.at, to };
    }
  for (const m of sheet.merges)
    [right, bottom] = [Math.max(right, m.right), Math.max(bottom, m.bottom)];
  for (const ch of sheet.charts)
    if (ch.at !== null)
      [right, bottom] = [Math.max(right, ch.at.right), Math.max(bottom, ch.at.bottom)];
  const far = Math.max(right, spill?.to ?? 1);
  return {
    left: 1,
    right: far,
    bare: right,
    bottom,
    spill: spill !== null && spill.to > valued && spill.to === far ? { ...spill, within: right } : null,
  };
}

/**
 * Columns `left` to `right` laid onto pages `room` points wide at `scale`; every page after the first prints the
 * repeated columns at its left first.
 */
function acrossOf(
  sheet: SheetModel,
  [left, right]: readonly [number, number],
  room: number,
  scale: number,
): PrintEstimate["across"] {
  const t = sheet.print.titleCols;
  let titles = 0;
  if (t !== null) for (let c = t.first; c <= t.last; c++) titles += columnPoints(sheet, c);
  titles = (titles * scale) / 100;
  const out: { first: number; last: number }[] = [];
  let used = 0;
  for (let col = left; col <= right; col++) {
    const w = (columnPoints(sheet, col) * scale) / 100;
    const last = out.at(-1);
    if (last === undefined || used + w > room + 0.01) {
      out.push({ first: col, last: col });
      used = (last === undefined ? 0 : titles) + w;
    } else {
      last.last = col;
      used += w;
    }
  }
  return out;
}

/** The rows of each page down: rows at their heights, title rows again atop every later page. */
function downOf(sheet: SheetModel, bottom: number, room: number, scale: number): Span[] {
  const height = (r: number): number => {
    const row = sheet.rows.get(r);
    return row?.hidden === true ? 0 : ((row?.size ?? ROW_PT) * ROW_SHARE * scale) / 100;
  };
  const t = sheet.print.titleRows;
  let titles = 0;
  if (t !== null) for (let r = t.first; r <= t.last; r++) titles += height(r);
  const pages: Span[] = [{ first: 1, last: 1 }];
  let used = 0;
  for (let r = 1; r <= bottom; r++) {
    const h = height(r);
    const page = pages.at(-1) ?? { first: r, last: r };
    if (used + h > room + 0.01 && r > page.first) {
      pages.push({ first: r, last: r });
      used = titles;
    } else page.last = r;
    used += h;
  }
  return pages;
}

/**
 * The pages across a block of columns `left` to `right` prints on, with the sheet as it is: one page when the sheet
 * prints one page wide, which shrinks to take it.
 */
export function pagesAcross(
  model: WorkbookModel,
  sheet: SheetModel,
  left: number,
  right: number,
): number[] {
  if (sheet.print.fitWidth) return [1];
  const paper = PAPERS[sheet.paper.size] ?? LETTER;
  const m = sheet.paper.margins;
  const room = (sheet.print.landscape ? paper.h : paper.w) - (m.left + m.right) * 72;
  const ext = extentOf(model, sheet);
  const span = [Math.min(left, ext.left), Math.max(right, ext.right)] as const;
  const across = acrossOf(sheet, span, room, sheet.paper.scale ?? 100);
  const pageOf = (col: number): number =>
    across.findIndex((p) => col >= p.first && col <= p.last) + 1;
  const out: number[] = [];
  for (let p = pageOf(left); p <= pageOf(right); p++) out.push(p);
  return out;
}

/** The scale and the pages across of columns `left` to `right`: one page wide comes to the whole percent that fits. */
function widthOf(
  sheet: SheetModel,
  [left, right]: readonly [number, number],
  room: number,
  digit = DIGIT_PX,
): { readonly scale: number; readonly across: PrintEstimate["across"] } {
  let total = 0;
  for (let col = left; col <= right; col++) total += columnPoints(sheet, col, digit);
  const scale = sheet.print.fitWidth
    ? Math.max(10, Math.min(100, Math.floor((room / total) * 100)))
    : (sheet.paper.scale ?? 100);
  return { scale, across: acrossOf(sheet, [left, right], room, scale) };
}

export function printEstimate(model: WorkbookModel, sheet: SheetModel): PrintEstimate {
  const paper = PAPERS[sheet.paper.size] ?? LETTER;
  const landscape = sheet.print.landscape;
  const [w, h] = landscape ? [paper.h, paper.w] : [paper.w, paper.h];
  const m = sheet.paper.margins;
  const room = { w: w - (m.left + m.right) * 72, h: h - (m.top + m.bottom) * 72 };
  const ext = extentOf(model, sheet);
  const wide = widthOf(sheet, [ext.left, ext.right], room.w);
  const across = wide.across;
  const bare = widthOf(sheet, [ext.left, ext.bare], room.w);
  const spills = bare.scale !== wide.scale || bare.across.length !== across.length;
  const macDown = downOf(sheet, ext.bottom, room.h, wide.scale);
  const narrow = sheet.print.fitWidth
    ? widthOf(sheet, [ext.left, ext.right], room.w, NARROW_DIGIT_PX).scale
    : wide.scale;
  const narrowDown = downOf(sheet, ext.bottom, room.h, narrow);
  const taller = narrowDown.length > macDown.length;
  const [scale, rowsDown] = taller ? [narrow, narrowDown] : [wide.scale, macDown];
  const down = rowsDown.length;
  const last = rowsDown.at(-1);
  const lastRows = last === undefined ? 0 : last.last - last.first + 1;
  const shown = lastShown(model, sheet, ext.bottom);
  const shownDown = downOf(sheet, Math.max(1, shown), room.h, scale).length;
  const blank = down > shownDown ? { first: shown + 1, page: shownDown + 1 } : null;
  const pageOf = (col: number): number =>
    across.findIndex((p) => col >= p.first && col <= p.last) + 1;
  const pageDown = (row: number): number =>
    rowsDown.findIndex((p) => row >= p.first && row <= p.last) + 1;
  const run = (a: number, z: number): number[] =>
    a === 0 || z === 0 ? [] : Array.from({ length: z - a + 1 }, (_, k) => a + k);
  const charts = sheet.charts.flatMap((c) =>
    c.at === null
      ? []
      : [
          {
            chart: c.n,
            title: c.title,
            at: c.at,
            pages: run(pageOf(c.at.left), pageOf(c.at.right)),
            down: run(pageDown(c.at.top), pageDown(c.at.bottom)),
          },
        ],
  );
  return {
    paper: paper.name,
    landscape,
    fitWidth: sheet.print.fitWidth,
    scale,
    across,
    down,
    ...(taller ? { mac: { scale: wide.scale, down: macDown.length } } : {}),
    rowsDown,
    lastRows,
    bottom: ext.bottom,
    blank,
    spill: spills ? ext.spill : null,
    bare: { wide: bare.across.length, scale: bare.scale },
    charts,
  };
}

/**
 * What a sheet prints past its first page across: whether cells that hold something do, and the charts that reach
 * there; and the cells of columns 1 to `keys` whose text runs past them, which those columns repeated at the left of
 * each page cut at their edge on the pages after the first.
 */
export function pastFirstPage(
  model: WorkbookModel,
  sheet: SheetModel,
  keys: number,
): {
  readonly cells: boolean;
  readonly charts: readonly number[];
  readonly cut: readonly CellAt[];
} {
  const e = printEstimate(model, sheet);
  const [first, last] = [e.across[0]?.last ?? MAX_COLS, e.across.at(-1)?.last ?? MAX_COLS];
  let cells = false;
  const cut: CellAt[] = [];
  for (const r of sheet.cells.rowNumbers())
    for (const c of sheet.cells.row(r)) {
      if (!holds(c) || r > e.bottom) continue;
      if (c.at.col > first && c.at.col <= last) cells = true;
      if (c.at.col <= keys && runsTo(model, sheet, c) > keys) cut.push(c.at);
    }
  return {
    cells,
    charts: e.charts.filter((c) => c.pages.some((p) => p > 1)).map((c) => c.chart),
    cut,
  };
}
