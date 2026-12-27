// A long text that runs on over the empty cells beside it past the last column of values, so that the sheet prints more
// pages across than its table takes, or shrinks where it is set to print on one: the cell, how many pages or how small,
// and the text wrapped over the table's width, or left off the paper where it stands under the table.
import type { Finding } from "@agentic-office/service/ao/check";
import { atWidths } from "@agentic-office/service/ao/xlsx";
import { linesWithin, printEstimate, type PrintEstimate } from "@agentic-office/service/core/printing";
import { isFilled, lineHeight, regionsOf } from "@agentic-office/service/core/regions";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1, type CellAt } from "@agentic-office/types";
import { cellsOn, listed, placesOf } from "./book-places.ts";
import { across, both, type Laid } from "./book-laid.ts";

/** One line more for every so many of a wrapped text, as programs break lines each in its own way. */
const SPARE = 5;
/** Texts and heights named one by one. */
const NAMED = 3;

const a1 = ({ row, col }: Pick<CellAt, "row" | "col">): string => formatA1({ top: row, bottom: row, left: col, right: col }, null);

/** Whether a text alone makes the sheet print more pages across than its values take. */
export const runsWide = (l: Laid): boolean => both(l, (e) => e.spill !== null && e.across.length > e.bare.wide);

/** The percent under which a print is hard to read, and how many times larger the sheet would print without the text that shrinks it. */
export const SMALL = 60;
const LARGER = 1.4;
/** Whether a text alone shrinks a sheet that is set to print one page wide to a size that is hard to read. */
export const runsSmall = (l: Laid): boolean => both(l, (e) => e.spill !== null && e.across.length === 1 && e.scale < SMALL && e.bare.scale >= e.scale * LARGER);

/** "row 22 45": the height in points that shows a text wrapped over the columns from its own to `last`. */
function heightOver(model: WorkbookModel, sheet: SheetModel, at: CellAt, last: number): string[] {
  const c = sheet.cells.get(at.row, at.col);
  const lines = c === undefined || at.col >= last ? null : (linesWithin(model, sheet, c, last)?.lines ?? null);
  if (c === undefined || lines === null) return [];
  return [`row ${at.row} ${Math.ceil((lines + Math.floor(lines / SPARE)) * lineHeight(model.styles.classOf(c.xf)?.font.size ?? 11))}`];
}

/** The cells whose texts run on past the last column of values, by row; none where none does. */
export const running = (e: PrintEstimate): readonly CellAt[] =>
  e.spill === null ? [] : [e.spill.at, ...e.spill.others].toSorted((a, b) => a.row - b.row || a.col - b.col);

/**
 * The shorter texts of a list that run over their column as well, in the look of those of `cells` they stand above or
 * under with no gap: with the long ones wrapped alone, the rows of the list are uneven.
 */
function shorter(model: WorkbookModel, sheet: SheetModel, cells: readonly CellAt[]): CellAt[] {
  const heads = new Set(regionsOf(sheet, model).map((r) => r.headerRow));
  const seen = new Set(cells.map(a1));
  const out: CellAt[] = [];
  for (const at of cells) {
    const xf = sheet.cells.get(at.row, at.col)?.xf;
    for (const step of [-1, 1])
      for (let row = at.row + step; ; row += step) {
        const c = sheet.cells.get(row, at.col);
        if (c === undefined || !isFilled(c) || seen.has(a1(c.at))) break;
        seen.add(a1(c.at));
        if (c.xf === xf && !heads.has(row) && (linesWithin(model, sheet, c, at.col)?.lines ?? 1) > 1) out.push(c.at);
      }
  }
  return out;
}

/** The width of a column for texts that take several lines. */
const WIDE = 60;
/** A column narrower than this in which a text would take more lines than this is made wider first. */
const [NARROW, TALL] = [30, 4];
/** The widths to choose from, those past 60 for a sheet of one column, and the percent that a sheet set to one page across keeps. */
const WIDTHS = [30, 45, WIDE, 75, 90];
const KEPT = 75;
/** How wide LibreOffice prints a column beside Excel for Mac, by their digits (book-laid.ts). */
const OFFICE = 7.4 / 8;
/**
 * The width at which the texts of a narrow column take two or three lines and not one for every word, as far as the
 * sheet has the room for it on its pages; null where the column is wide enough or there is no room.
 */
export function roomier(model: WorkbookModel, sheet: SheetModel, cells: readonly CellAt[]): number | null {
  const col = cells[0]?.col ?? 0;
  const own = sheet.cols.get(col)?.size ?? sheet.defaultWidth;
  const linesIn = (s: SheetModel): number =>
    Math.max(...cells.flatMap((at) => { const c = s.cells.get(at.row, at.col); return c === undefined ? [] : [linesWithin(model, s, c, at.col)?.lines ?? Infinity]; }));
  if (own >= NARROW || cells.some((c) => c.col !== col) || linesIn(sheet) <= TALL) return null;
  const isAlone = sheet.used?.left === sheet.used?.right;
  // A page that just holds the columns in LibreOffice may end before the last one in Excel for Mac.
  const all = Array.from({ length: Math.max(col, sheet.used?.right ?? 1) }, (_, k) => k + 1);
  const pages = (s: SheetModel): PrintEstimate["bare"][] =>
    [s, atWidths(s, new Map(all.map((c) => [c, (s.cols.get(c)?.size ?? s.defaultWidth) * OFFICE])))].map((x) => printEstimate(model, x).bare);
  const before = pages(sheet);
  const fits = WIDTHS.filter((w) => w > own && (isAlone || w <= WIDE)).flatMap((w) => {
    const to = atWidths(sheet, new Map([[col, w]]));
    const fit = pages(to).every(({ wide, scale }, k) => wide <= (before[k]?.wide ?? 1) && scale >= Math.min(before[k]?.scale ?? 100, KEPT));
    return fit ? [{ w, lines: linesIn(to) }] : [];
  });
  return (fits.find((x) => x.lines <= (isAlone ? 2 : 3)) ?? fits.at(-1))?.w ?? null;
}

/** "merge A22 to E22, wrap the text there and make row 22 60 points high": the texts of `cells` held within column `last`. */
export function wrapWithin(model: WorkbookModel, sheet: SheetModel, cells: readonly CellAt[], last: number): string {
  const over = cells.filter((c) => c.col < last);
  if (over.length === 0) {
    // A height stored for a row holds it at one line, under which the others hide.
    const set = [...new Set(cells.filter((c) => sheet.rows.get(c.row)?.size != null).map((c) => c.row))];
    const off = set.length === 0 ? "" : `, and take the height off ${set.length === 1 ? `row ${set[0] ?? ""}` : "their rows"}`;
    const more = shorter(model, sheet, cells);
    const all = [...cells, ...more].toSorted((a, b) => a.row - b.row || a.col - b.col);
    const too = more.length === 0 ? "" : `: the shorter ${more.length === 1 ? "one runs" : "ones run"} over it too`;
    const width = roomier(model, sheet, cells);
    if (width !== null) return `set column ${columnLetters(cells[0]?.col ?? 1)} to width ${width} and wrap ${placesOf(all)} there${off}${too}`;
    return `wrap ${placesOf(all)} in ${all.length === 1 ? "its" : "their"} column${off}${too}`;
  }
  const heights = over.flatMap((at) => heightOver(model, sheet, at, last));
  const high = heights.length === 0 ? "" : ` and make ${listed(heights.slice(0, NAMED))} points high${heights.length > NAMED ? ", and the others by their lines" : ""}`;
  const each = over.slice(0, NAMED).map((c) => `${a1(c)} to ${a1({ row: c.row, col: last })}`);
  const more = over.length > NAMED ? `, and ${over.length - NAMED} more ${over.length - NAMED === 1 ? "text" : "texts"} with the cells beside them to column ${columnLetters(last)}` : "";
  return `merge ${listed(each)}${more}, wrap the text there${high}`;
}

/** What mends the texts of a list, that all but a few stand in one column: the cells of a list that are merged can be neither sorted nor filtered. */
function wrapInList(sheet: SheetModel, cells: readonly CellAt[], last: number): string | null {
  const [own = []] = [...Map.groupBy(cells, (c) => c.col).values()].toSorted((a, b) => b.length - a.length);
  const [first] = own;
  if (first === undefined || first.col >= last || own.length <= NAMED || (cells.length - own.length) * NAMED > own.length) return null;
  const off = cells.some((c) => sheet.rows.get(c.row)?.size != null) ? ", and take the height off their rows" : "";
  return `${(sheet.cols.get(first.col)?.size ?? sheet.defaultWidth) < WIDE ? `set column ${columnLetters(first.col)} to width ${WIDE} and ` : ""}wrap its texts there${own.length < cells.length ? ", and the others in their columns" : ""}${off}`;
}

/** The last row that holds anything but the texts that run on: a value, another text, a chart or a picture. */
function keptTo(sheet: SheetModel, runs: readonly CellAt[]): number {
  const own = new Set(runs.map(a1));
  const rows = sheet.cells.rowNumbers().filter((r) => sheet.cells.row(r).some((c) => isFilled(c) && !own.has(a1(c.at))));
  return Math.max(0, ...rows, ...sheet.charts.map((c) => c.at?.bottom ?? 0));
}

export function runFinding({ model, sheet, mac, office, windows }: Laid): Finding[] {
  // One that ends on the last page of the columns in one program can run past it in the other, whose columns are narrower.
  const cells = [...new Map([...running(mac), ...running(office)].map((c) => [a1(c), c])).values()].toSorted((a, b) => a.row - b.row || a.col - b.col);
  const [first] = cells;
  if (first === undefined || mac.spill === null) return [];
  const [one, last] = [cells.length === 1, mac.bare.last];
  const wrap = wrapInList(sheet, cells, last) ?? wrapWithin(model, sheet, cells, last);
  const kept = keptTo(sheet, cells);
  const under = regionsOf(sheet, model).some((r) => r.headerRow !== null) && cells.every((c) => c.row > kept);
  const off = under ? `, or set the print area to ${formatA1({ top: 1, left: 1, bottom: kept, right: last }, null)}, which leaves ${one ? "it" : "them"} off the paper` : "";
  const runs = `${one ? "the text runs on" : "the texts run on"} over the empty cells${one ? "" : ", the longest"} to about column ${columnLetters(mac.spill.to)}`;
  const pages = `so the sheet prints ${across({ model, mac, office })} pages across${mac.bare.wide === office.bare.wide ? ` and not ${mac.bare.wide}` : ", more than its columns take"}`;
  const small = `so the sheet, set to one page across, prints at about ${mac.scale}% and not ${mac.bare.scale}%`;
  return [{ key: `printrun ${sheet.name} ${a1(first)}`, at: cellsOn(sheet.name, cells), seen: `${runs}, ${runsSmall({ model, sheet, mac, office, windows }) ? small : pages}`, fix: `${wrap.charAt(0).toUpperCase()}${wrap.slice(1)}${off}`, rank: 2 }];
}
