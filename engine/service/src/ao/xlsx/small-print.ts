// A sheet one page wide that prints too small to read, in a receipt's words: what sets its width, and the lines that
// make it print larger, with the scale the sheet comes to once they are written. Where one text cut into lines down its
// column does it, the sheet's print line has said so (core/printing splitText), and the flag leads there. Else, in this
// order, as far as each is needed: text that runs past the last column wraps in its own; the widest columns are capped at one width, their longer texts wrapped; the page is turned; and where
// that is still faint, as in a sheet of many columns, it prints several pages across with its first columns on each.
import { FAINT, type PrintPages } from "@agentic-office/contracts";
import { columnLetters, formatA1, type CellAt, type XfIndex } from "@agentic-office/types";
import { columnPoints, printEstimate, splitOf, textPoints, type PrintEstimate } from "../../core/printing/index.ts";
import { isFilled } from "../../core/regions/index.ts";
import { shownText } from "../../core/regions/shown.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { wordsOfClass } from "./looks.ts";

/** Below this percent of its size, or with its text under so many points, a print is too small to read. */
const SMALL = 50;
const LEAST = 6;
/** The scale the lines aim at, and the narrowest cap on the columns that still reads: upright, and turned. */
const READABLE = 70;
const UPRIGHT = 40;
const TURNED = 24;
/** Cells or columns named one by one; past this many the rest are counted. */
const NAMED = 4;

const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;
const a1 = (at: CellAt, last = at.row): string =>
  formatA1({ top: at.row, left: at.col, bottom: last, right: at.col }, null);
const widthOf = (s: SheetModel, col: number): number => s.cols.get(col)?.size ?? s.defaultWidth;

/** The size most of the sheet's filled cells have, in points. */
function bodySize(model: WorkbookModel, s: SheetModel): number {
  const count = new Map<number, number>();
  for (const r of s.cells.rowNumbers())
    for (const c of s.cells.row(r)) {
      const size = model.styles.classOf(c.xf)?.font.size;
      if (size !== undefined && isFilled(c)) count.set(size, (count.get(size) ?? 0) + 1);
    }
  return [...count].toSorted((x, y) => y[1] - x[1])[0]?.[0] ?? 11;
}

/**
 * Whether a sheet set one page wide prints too small to read, and where the way out is said: "split" in the sheet's
 * print line, as its text cut into lines; "flag" in the flag, which then says what sets the width too. null for neither.
 */
export function printsSmall(model: WorkbookModel, s: SheetModel): "split" | "flag" | null {
  const e = printEstimate(model, s);
  if (!e.fitWidth || e.scale >= FAINT) return null;
  if (e.scale >= SMALL && (bodySize(model, s) * e.scale) / 100 >= LEAST) return null;
  return e.spill !== null && e.bare.scale >= FAINT && splitOf(model, s, e.spill) !== null ? "split" : "flag";
}

/** A sheet's pages without what sets their width, which its flag says. */
export function withoutCause(p: PrintPages): PrintPages {
  const { split: _, ...rest } = p;
  return { ...rest, widest: null, spill: null };
}

/** The widest a column may be for the sheet's columns to print at `READABLE`, from the scale they print at now. */
function capOf(s: SheetModel, e: PrintEstimate): number {
  const cols = Array.from({ length: e.bare.last }, (_, i) => i + 1).filter((c) => columnPoints(s, c) > 0);
  const widths = cols.map((c) => widthOf(s, c));
  const room = (widths.reduce((n, w) => n + w, 0) * e.bare.scale) / READABLE;
  let cap = Math.floor(Math.max(...widths));
  while (cap > 1 && widths.reduce((n, w) => n + Math.min(w, cap), 0) > room) cap--;
  return cap;
}

/** The sheet with every column wider than `cap` that wide, or as wide as the longest number in it needs. */
function capped(model: WorkbookModel, s: SheetModel, last: number, cap: number): { sheet: SheetModel; set: number[] } {
  const cols = new Map(s.cols);
  const set: number[] = [];
  const need = new Map<number, number>();
  for (const r of s.cells.rowNumbers())
    for (const c of s.cells.row(r))
      if (isFilled(c) && c.input.kind !== "text" && c.cached?.kind !== "text")
        need.set(c.at.col, Math.max(need.get(c.at.col) ?? 0, shownText(c, model).shown.length + 2));
  for (let col = 1; col <= last; col++) {
    const size = Math.max(cap, need.get(col) ?? 0);
    const now = cols.get(col);
    if (now === undefined || now.hidden || widthOf(s, col) <= size) continue;
    cols.set(col, { ...now, size });
    set.push(col);
  }
  return { sheet: { ...s, cols }, set };
}

/** The typed or worked out texts of columns `cols` longer than their column, that no wrap or merge holds in it. */
function longTexts(model: WorkbookModel, s: SheetModel, cols: readonly number[]): CellModel[] {
  return s.cells.rowNumbers().flatMap((r) =>
    s.cells.row(r).filter((c) => {
      if (!cols.includes(c.at.col) || (c.input.kind !== "text" && c.cached?.kind !== "text")) return false;
      if (model.styles.classOf(c.xf)?.align.wrap === true) return false;
      if (s.merges.some((m) => r >= m.top && r <= m.bottom && c.at.col >= m.left && c.at.col <= m.right)) return false;
      return textPoints(model, c, shownText(c, model).shown) > columnPoints(s, c.at.col);
    }),
  );
}

/** The format.md lines that wrap `cells` and keep their looks: "`C4:C6: bold · wrap`", or in words for many. */
function wrapLines(model: WorkbookModel, cells: readonly CellModel[]): string[] {
  const base = model.styles.classOf(0 as XfIndex);
  const runs: { at: CellAt; last: number; words: string }[] = [];
  if (cells.length === 0) return [];
  for (const c of cells.toSorted((x, y) => x.at.col - y.at.col || x.at.row - y.at.row)) {
    const k = model.styles.classOf(c.xf);
    const words = [...(k === undefined ? [] : wordsOfClass(k, base)), "wrap"].join(" · ");
    const up = runs.at(-1);
    if (up !== undefined && up.at.col === c.at.col && up.last + 1 === c.at.row && up.words === words) up.last = c.at.row;
    else runs.push({ at: c.at, last: c.at.row, words });
  }
  if (runs.length <= NAMED) return runs.map((r) => `\`${a1(r.at, r.last)}: ${r.words}\``);
  const cols = [...new Set(runs.map((r) => columnLetters(r.at.col)))];
  return [`\`wrap\` added to the lines of the long texts in column${cols.length === 1 ? "" : "s"} ${listed(cols)}`];
}

/** What sets the width: the texts that run past the last column, else the columns that take half of it, else all. */
function causeOf(s: SheetModel, e: PrintEstimate): string {
  if (e.spill !== null) {
    const ats = [e.spill.at, ...e.spill.others].toSorted((x, y) => x.row - y.row || x.col - y.col).map((at) => a1(at));
    const some = ats.length <= NAMED ? listed(ats) : `${ats.slice(0, NAMED).join(", ")} and ${ats.length - NAMED} more cells`;
    const [text, runs] = ats.length === 1 ? ["text of", "runs"] : ["texts of", "run"];
    return `the ${text} ${some}, which ${runs} past column ${columnLetters(e.spill.within)} as far as column ${columnLetters(e.spill.to)}, set${ats.length === 1 ? "s" : ""} its width`;
  }
  const cols = Array.from({ length: e.bare.last }, (_, i) => i + 1).filter((c) => columnPoints(s, c) > 0);
  const half = cols.reduce((n, c) => n + columnPoints(s, c), 0) / 2;
  const wide: number[] = [];
  let sum = 0;
  for (const c of cols.toSorted((x, y) => columnPoints(s, y) - columnPoints(s, x))) {
    if (sum >= half) break;
    wide.push(c);
    sum += columnPoints(s, c);
  }
  if (wide.length >= NAMED) return `its ${cols.length} columns set its width`;
  wide.sort((x, y) => x - y);
  const one = wide.length === 1;
  return `column${one ? "" : "s"} ${listed(wide.map((c) => columnLetters(c)))}, ${listed(wide.map((c) => String(widthOf(s, c))))} wide, set${one ? "s" : ""} its width`;
}

/** The lines to write and the scale they come to. */
function wayOut(model: WorkbookModel, s: SheetModel, e: PrintEstimate): string {
  const lines = (parts: readonly string[], scale: number): string =>
    `with ${listed(parts)}, it prints at about ${scale}%`;
  const under = `under ## ${s.name} in format.md`;
  const spilled = e.spill === null ? [] : [e.spill.at, ...e.spill.others].flatMap((x) => s.cells.get(x.row, x.col) ?? []);
  if (e.spill !== null && e.bare.scale >= FAINT)
    return lines([`${listed(wrapLines(model, spilled))} ${under}`], e.bare.scale);
  for (const landscape of s.print.landscape ? [true] : [false, true]) {
    const page = { ...s, print: { ...s.print, landscape } };
    const now = printEstimate(model, page);
    const cap = capOf(page, now);
    if (cap < (landscape ? TURNED : UPRIGHT)) continue;
    const { sheet, set } = capped(model, page, now.bare.last, cap);
    const then = printEstimate(model, sheet).bare.scale;
    if (then < FAINT) continue;
    const widths = set.map((c) => `${columnLetters(c)} ${widthOf(sheet, c)}`).join(" · ");
    const texts = [...new Set([...spilled, ...longTexts(model, sheet, set)])];
    const looks = [...(set.length === 0 ? [] : [`\`widths: ${widths}\``]), ...wrapLines(model, texts)];
    const turn = landscape && !s.print.landscape ? ["` · landscape` on its line in book.md"] : [];
    return lines([...(looks.length === 0 ? [] : [`${listed(looks)} ${under}`]), ...turn], then);
  }
  const keys = Math.max(1, s.frozen?.cols ?? 0);
  const key = keys === 1 ? "column A" : `columns A to ${columnLetters(keys)}`;
  const across = printEstimate(model, { ...s, print: { ...s.print, fitWidth: false, titleCols: { first: 1, last: keys } } }).bare;
  return `with \` · prints ${key} at the left of each page\` in place of \` · one page wide\` on its line in book.md, it prints ${across.wide} pages across at about ${across.scale}%`;
}

/**
 * The ⚑ line of a sheet that prints too small to read: its scale, `was` the one before the save where that was larger,
 * what sets its width, and the lines that make it readable.
 */
export function smallPrint(model: WorkbookModel, s: SheetModel, was: number | null): string {
  const e = printEstimate(model, s);
  const size = bodySize(model, s);
  const before = was === null || was <= e.scale ? "" : `, about ${was}% before this save`;
  const points = Math.max(1, Math.round((size * e.scale) / 100));
  const small = `⚑ ${s.name} prints too small to read: at about ${e.scale}% of its size${before}, its ${size} point text at about ${points}`;
  return e.spill !== null && printsSmall(model, s) === "split"
    ? `${small}; ${a1(e.spill.at)}'s text written in lines, as said above, makes it readable`
    : `${small}. As it is, ${causeOf(s, e)}; ${wayOut(model, s, e)}`;
}
