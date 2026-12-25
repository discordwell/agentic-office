// How a sheet prints in Excel, known without drawing it: the columns each page across holds, the scale a one-page-wide
// set-up comes to, the pages down, and the pages each chart spans. Measured against Excel 16 on a Mac: a column w wide
// prints trunc(8w + 0.5) pixels at 96 to the inch, since a Calibri 11 digit is 8 pixels there (Excel on Windows takes
// 7, so it fits about 1/8 more); text that runs from its cell over empty ones widens the print as far as it runs,
// measured with Calibri's advances; fitted to pages across or down is the whole percent at which both fit; the paper is
// Letter unless the sheet names another.
import { MAX_COLS, type CellAt } from "@agentic-office/types";
import { shownText } from "../regions/shown.ts";
import { fitsPages, type CellModel, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import { extentOf, runsTo, type Run } from "./extent.ts";
import { columnPoints, DIGIT_PX, holds, NARROW_DIGIT_PX } from "./measure.ts";
import { paperNamed } from "./papers.ts";

/** A row prints 19 of the 20 pixels it shows (15 points prints 14.25). */
const ROW_SHARE = 0.95;
const ROW_PT = 15;

export interface PrintEstimate {
  readonly paper: string;
  readonly landscape: boolean;
  readonly fitWidth: boolean;
  /** Percent: 100, the sheet's own scale, or the whole percent the pages it is fitted to come to. */
  readonly scale: number;
  /**
   * Where the pages down a sheet is fitted to set its scale: the scale and the pages down were it fitted to none;
   * null where its width or its own scale does.
   */
  readonly heldDown: { readonly scale: number; readonly down: number } | null;
  /** The columns of each page across, first to last. */
  readonly across: readonly { readonly first: number; readonly last: number }[];
  /** The same where columns print narrower (Excel for Windows, LibreOffice); absent where the pages end at the same ones. */
  readonly narrowAcross?: PrintEstimate["across"];
  /** Pages down, at the rows' heights; about, as a wrapped row's height is Excel's to set. */
  readonly down: number;
  /**
   * A sheet set one page wide that prints more pages down where columns print narrower (Excel for Windows,
   * LibreOffice) is estimated so, and this is Excel for Mac's scale and pages down; absent where they agree.
   */
  readonly mac?: { readonly scale: number; readonly down: number };
  /** The rows of each page down, first to last; a later page prints the repeated rows above its own. */
  readonly rowsDown: readonly { readonly first: number; readonly last: number }[];
  /** The rows of each page down as Excel for Mac lays them, and as programs whose columns print narrower do. */
  readonly laidDown: readonly PrintEstimate["rowsDown"][];
  /** The rows of each page down at their whole heights, as LibreOffice prints them: no program puts fewer on a page. */
  readonly wholeDown: PrintEstimate["rowsDown"];
  /**
   * Of a sheet fitted to pages that has breaks of its own, the same three with the breaks kept: LibreOffice keeps them, and
   * whether Excel does is told both ways. None for another sheet, whose pages end at its breaks in every program.
   */
  readonly brokenDown: readonly PrintEstimate["rowsDown"][];
  /** Rows on the last page down, and the last row printed. */
  readonly lastRows: number;
  readonly bottom: number;
  /**
   * The first of the rows at the end that print but show nothing, and the first page down that holds only such
   * rows; null when the last page shows something.
   */
  readonly blank: { readonly first: number; readonly page: number } | null;
  /**
   * The text that runs furthest past the last column holding a value, the column it reaches, the last column printed
   * were it in its cell, and each other cell whose text sets the printed width too once this one's does not.
   */
  readonly spill: {
    readonly at: CellAt;
    readonly to: number;
    readonly within: number;
    readonly others: readonly CellAt[];
  } | null;
  /**
   * Pages across, the scale and the last column were no text to run past its cell, as wrapped text prints: `across`'s
   * length and `scale` where spill is null.
   */
  readonly bare: { readonly wide: number; readonly scale: number; readonly last: number };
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

/** A page's rows, first to last. */
interface Span {
  first: number;
  last: number;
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
  digit = DIGIT_PX,
): PrintEstimate["across"] {
  const t = sheet.print.titleCols;
  let titles = 0;
  if (t !== null) for (let c = t.first; c <= t.last; c++) titles += columnPoints(sheet, c, digit);
  titles = (titles * scale) / 100;
  const out: { first: number; last: number }[] = [];
  let used = 0;
  for (let col = left; col <= right; col++) {
    const w = (columnPoints(sheet, col, digit) * scale) / 100;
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

/** The runs of rows printed, each of which starts a page: one, but for a print area of several ranges. */
type Rows = readonly { readonly first: number; readonly last: number }[];

/** The runs of `parts` with one more from each row on that a break stands before. */
const brokenAt = (parts: Rows, breaks: readonly number[]): Rows =>
  parts.flatMap(({ first, last }) => {
    const ends = [...new Set(breaks)].filter((r) => r >= first && r < last).toSorted((a, b) => a - b);
    return [first, ...ends.map((r) => r + 1)].map((from, k) => ({ first: from, last: ends[k] ?? last }));
  });

/** The rows of `parts` up to row `last`, of the first at least one. */
const upTo = (parts: Rows, last: number): Rows =>
  parts.flatMap((p, k) => (k > 0 && p.first > last ? [] : [{ first: p.first, last: Math.max(p.first, Math.min(p.last, last)) }]));

/**
 * The rows of each page down: rows at `share` of their heights, title rows again atop every later page, and atop the
 * first where a print area starts below them.
 */
function downOf(sheet: SheetModel, parts: Rows, room: number, scale: number, share = ROW_SHARE): Span[] {
  const height = (r: number): number => {
    const row = sheet.rows.get(r);
    return row?.hidden === true ? 0 : ((row?.size ?? ROW_PT) * share * scale) / 100;
  };
  const t = sheet.print.titleRows;
  let titles = 0;
  if (t !== null) for (let r = t.first; r <= t.last; r++) titles += height(r);
  const pages: Span[] = [];
  for (const { first, last } of parts) {
    let page = { first, last: first };
    pages.push(page);
    let used = t !== null && t.last < first ? titles : 0;
    for (let r = first; r <= last; r++) {
      const h = height(r);
      if (used + h > room + 0.01 && r > page.first) {
        pages.push((page = { first: r, last: r }));
        used = titles;
      } else page.last = r;
      used += h;
    }
  }
  return pages;
}

const LEAST = 10;
/** The largest whole percent from 10 to `most` that `fits`; 10, Excel's least, where none does. */
function largest(most: number, fits: (scale: number) => boolean): number {
  let [low, high] = [LEAST, Math.max(LEAST, most)];
  while (low < high) {
    const mid = (low + high + 1) >> 1;
    if (fits(mid)) low = mid;
    else high = mid - 1;
  }
  return low;
}

/**
 * The most a sheet's rows let it print at: its own scale, or for one fitted to pages 100% or the percent at which its
 * rows keep to the pages down it is fitted to.
 */
function mostOf(sheet: SheetModel, rows: Rows, room: number): number {
  const { tall } = sheet.print.page;
  if (tall !== null) return largest(100, (scale) => downOf(sheet, rows, room, scale).length <= tall);
  return fitsPages(sheet.print) ? 100 : (sheet.paper.scale ?? 100);
}

/** Its paper as it lies, and the room between its margins, in points. */
function pageOf(sheet: SheetModel): { readonly paper: string; readonly w: number; readonly h: number } {
  const paper = paperNamed(sheet.paper.size);
  const [w, h] = sheet.print.landscape ? [paper.h, paper.w] : [paper.w, paper.h];
  const m = sheet.paper.margins;
  return { paper: paper.name, w: w - (m.left + m.right) * 72, h: h - (m.top + m.bottom) * 72 };
}

/** The points between a sheet's margins, by the size of its cells. */
export const toMargin = (sheet: SheetModel): number => (pageOf(sheet).w * 100) / (sheet.paper.scale ?? 100);

/** The points from a sheet's left margin to its paper's right edge, by the size of its cells: what stands past them is on no paper. */
export function toPaperEdge(sheet: SheetModel): number {
  const { w } = pageOf(sheet);
  return ((w + sheet.paper.margins.right * 72) * 100) / (sheet.paper.scale ?? 100);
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
  const room = pageOf(sheet);
  const ext = extentOf(model, sheet);
  const span = [Math.min(left, ext.left), Math.max(right, ext.right)] as const;
  const { across } = widthOf(sheet, span, room.w, mostOf(sheet, ext.parts, room.h));
  const at = (col: number): number => across.findIndex((p) => col >= p.first && col <= p.last) + 1;
  const out: number[] = [];
  for (let p = at(left); p <= at(right); p++) out.push(p);
  return out;
}

/**
 * The scale, `most` at the largest, and the pages across of columns `left` to `right`: a sheet fitted to pages across
 * comes to the whole percent that fits.
 */
function widthOf(
  sheet: SheetModel,
  [left, right]: readonly [number, number],
  room: number,
  most: number,
  digit = DIGIT_PX,
): { readonly scale: number; readonly across: PrintEstimate["across"] } {
  let total = 0;
  for (let col = left; col <= right; col++) total += columnPoints(sheet, col, digit);
  const { wide } = sheet.print.page;
  const scale = sheet.print.fitWidth
    ? Math.max(LEAST, Math.min(most, Math.floor((room / total) * 100)))
    : wide === null
      ? most
      : largest(most, (x) => acrossOf(sheet, [left, right], room, x, digit).length <= wide);
  return { scale, across: acrossOf(sheet, [left, right], room, scale, digit) };
}

export function printEstimate(model: WorkbookModel, sheet: SheetModel): PrintEstimate {
  const room = pageOf(sheet);
  const ext = extentOf(model, sheet);
  const broken = brokenAt(ext.parts, sheet.breaks);
  const rows = fitsPages(sheet.print) ? ext.parts : broken;
  const most = mostOf(sheet, rows, room.h);
  const wide = widthOf(sheet, [ext.left, ext.right], room.w, most);
  const across = wide.across;
  const bare = widthOf(sheet, [ext.left, ext.bare], room.w, most);
  const spills = bare.scale !== wide.scale || bare.across.length !== across.length;
  const setsWidth = (x: Run): boolean => {
    const w = widthOf(sheet, [ext.left, x.to], room.w, most);
    return w.scale !== bare.scale || w.across.length !== bare.across.length;
  };
  const macDown = downOf(sheet, rows, room.h, wide.scale);
  const narrower = widthOf(sheet, [ext.left, ext.right], room.w, most, NARROW_DIGIT_PX);
  const narrow = sheet.print.fitWidth ? narrower.scale : wide.scale;
  // How far text runs past its cell is measured in the wider columns alone.
  const others = spills || across.every((p, k) => p.last === narrower.across[k]?.last) ? null : narrower.across;
  const narrowDown = downOf(sheet, rows, room.h, narrow);
  const taller = narrowDown.length > macDown.length;
  const [scale, rowsDown] = taller ? [narrow, narrowDown] : [wide.scale, macDown];
  const down = rowsDown.length;
  const last = rowsDown.at(-1);
  const lastRows = last === undefined ? 0 : last.last - last.first + 1;
  const shown = lastShown(model, sheet, ext.bottom);
  const shownDown = downOf(sheet, upTo(rows, shown), room.h, scale).length;
  const blank = down > shownDown ? { first: Math.max(ext.top, shown + 1), page: shownDown + 1 } : null;
  const pageAcross = (col: number): number =>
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
            pages: run(pageAcross(c.at.left), pageAcross(c.at.right)),
            down: run(pageDown(Math.max(c.at.top, ext.top)), pageDown(c.at.bottom)),
          },
        ],
  );
  const free = widthOf(sheet, [ext.left, ext.right], room.w, 100).scale;
  const heldDown =
    sheet.print.page.tall !== null && free > wide.scale
      ? { scale: free, down: downOf(sheet, rows, room.h, free).length }
      : null;
  return {
    paper: room.paper,
    landscape: sheet.print.landscape,
    fitWidth: sheet.print.fitWidth,
    scale,
    heldDown,
    across,
    ...(others === null ? {} : { narrowAcross: others }),
    down,
    ...(taller ? { mac: { scale: wide.scale, down: macDown.length } } : {}),
    rowsDown,
    laidDown: [macDown, narrowDown],
    wholeDown: downOf(sheet, rows, room.h, scale, 1),
    brokenDown: broken.length === rows.length ? [] : [downOf(sheet, broken, room.h, wide.scale), downOf(sheet, broken, room.h, narrow), downOf(sheet, broken, room.h, scale, 1)],
    lastRows,
    bottom: ext.bottom,
    blank,
    spill:
      spills && ext.spill !== null
        ? { ...ext.spill, others: ext.spill.others.filter(setsWidth).map((x) => x.at) }
        : null,
    bare: { wide: bare.across.length, scale: bare.scale, last: ext.bare },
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
