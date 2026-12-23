// A long text that runs on over the empty cells beside it past the last column of values, so that the sheet prints more
// pages across than its table takes, or shrinks where it is set to print on one: the cell, how many pages or how small,
// and the text wrapped over the table's width, or left off the paper where it stands under the table.
import type { Finding } from "@agentic-office/service/ao/check";
import { linesWithin, type PrintEstimate } from "@agentic-office/service/core/printing";
import { isFilled, lineHeight, regionsOf } from "@agentic-office/service/core/regions";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1, type CellAt } from "@agentic-office/types";
import { cellsOn, listed } from "./book-places.ts";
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

/** "merge A22 to E22, wrap the text there and make row 22 60 points high": the texts of `cells` held within column `last`. */
export function wrapWithin(model: WorkbookModel, sheet: SheetModel, cells: readonly CellAt[], last: number): string {
  const over = cells.filter((c) => c.col < last);
  if (over.length === 0) {
    // A height stored for a row holds it at one line, under which the others hide.
    const set = [...new Set(cells.filter((c) => sheet.rows.get(c.row)?.size != null).map((c) => c.row))];
    const off = set.length === 0 ? "" : `, and take the height off ${set.length === 1 ? `row ${set[0] ?? ""}` : "their rows"}`;
    return `wrap ${listed(cells.slice(0, NAMED).map(a1))} in ${cells.length === 1 ? "its" : "their"} column${off}`;
  }
  const heights = over.flatMap((at) => heightOver(model, sheet, at, last));
  const high = heights.length === 0 ? "" : ` and make ${listed(heights.slice(0, NAMED))} points high${heights.length > NAMED ? ", and the others by their lines" : ""}`;
  const each = over.slice(0, NAMED).map((c) => `${a1(c)} to ${a1({ row: c.row, col: last })}`);
  const more = over.length > NAMED ? `, and ${over.length - NAMED} more texts with the cells beside them to column ${columnLetters(last)}` : "";
  return `merge ${listed(each)}${more}, wrap the text there${high}`;
}

/** The last row that holds anything but the texts that run on: a value, another text, a chart or a picture. */
function keptTo(sheet: SheetModel, runs: readonly CellAt[]): number {
  const own = new Set(runs.map(a1));
  const rows = sheet.cells.rowNumbers().filter((r) => sheet.cells.row(r).some((c) => isFilled(c) && !own.has(a1(c.at))));
  return Math.max(0, ...rows, ...sheet.charts.map((c) => c.at?.bottom ?? 0));
}

export function runFinding({ model, sheet, mac, office, windows }: Laid): Finding[] {
  const cells = running(mac);
  const [first] = cells;
  if (first === undefined || mac.spill === null) return [];
  const [one, last] = [cells.length === 1, mac.bare.last];
  const wrap = wrapWithin(model, sheet, cells, last);
  const kept = keptTo(sheet, cells);
  const under = regionsOf(sheet, model).some((r) => r.headerRow !== null) && cells.every((c) => c.row > kept);
  const off = under ? `, or set the print area to ${formatA1({ top: 1, left: 1, bottom: kept, right: last }, null)}, which leaves ${one ? "it" : "them"} off the paper` : "";
  const runs = `${one ? "the text runs on" : "the texts run on"} over the empty cells${one ? "" : ", the longest"} to about column ${columnLetters(mac.spill.to)}`;
  const pages = `so the sheet prints ${across({ model, mac, office })} pages across${mac.bare.wide === office.bare.wide ? ` and not ${mac.bare.wide}` : ", more than its columns take"}`;
  const small = `so the sheet, set to one page across, prints at about ${mac.scale}% and not ${mac.bare.scale}%`;
  return [{ key: `printrun ${sheet.name} ${a1(first)}`, at: cellsOn(sheet.name, cells), seen: `${runs}, ${runsSmall({ model, sheet, mac, office, windows }) ? small : pages}`, fix: `${wrap.charAt(0).toUpperCase()}${wrap.slice(1)}${off}`, rank: 2 }];
}
