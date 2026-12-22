// A sheet one page wide that prints too small to read, in a receipt's words: what sets its width, and the lines that
// make it print larger, with the scale the sheet comes to once they are written. Where one text cut into lines down its
// column does it, the sheet's print line has said so (core/printing splitText), and the flag leads there. Else, in this
// order, as far as each is needed: a list with something beside it past an empty column prints alone (list-alone.ts), and
// what prints both is said after it; a chart that widens the page goes under the cells (chart-room.ts, which also keeps
// each other step from cutting a chart), or nearer where that is far down (chart-near.ts); text that runs past the last column wraps in its own, made as wide as the page has
// room for; the widest columns are capped at one width, their longer texts wrapped; the page is turned; and where that is
// still faint, as in a sheet of many columns, it prints several pages across with its first columns on each. Where the
// pages down it is fitted to set its size, those come first: the page turned, else as many pages down as it takes.
import { FAINT, type PrintPages } from "@agentic-office/contracts";
import { columnLetters, formatA1, type CellAt, type XfIndex } from "@agentic-office/types";
import { columnPoints, filledPages, pageSaid, printEstimate, splitOf, textPoints, type PrintEstimate } from "../../core/printing/index.ts";
import { isFilled } from "../../core/regions/index.ts";
import { shownText } from "../../core/regions/shown.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { repeatWords } from "./book.ts";
import { drawnSince, nearer, chartsPlaced } from "./chart-near.ts";
import { listAlone, withoutSaid } from "./list-alone.ts";
import { chartsPast, chartsWhole, chartWords } from "./chart-room.ts";
import { lookOf } from "./looks.ts";

/** Below this percent of its size, or with its text under so many points, those of 11 at FAINT, a print is too small to read. */
const SMALL = 50;
const LEAST = (FAINT * 11) / 100;
/** The scale the lines aim at, and the narrowest cap on the columns that still reads: upright, and turned. */
const READABLE = 70;
const UPRIGHT = 40;
const TURNED = 24;
/** The widest a column can be, in characters. */
const WIDEST = 255;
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
  if (!(e.fitWidth || e.heldDown !== null) || e.scale >= FAINT) return null;
  if (e.scale >= SMALL && (bodySize(model, s) * e.scale) / 100 >= LEAST) return null;
  if (e.heldDown !== null) return "flag";
  return e.spill !== null && e.bare.scale >= FAINT && splitOf(model, s, e.spill) !== null ? "split" : "flag";
}

/** A sheet's pages without what sets their width, which its flag says. */
export function withoutCause(p: PrintPages): PrintPages {
  const { split: _, ...rest } = p;
  return { ...rest, widest: null, spill: null };
}

/** The sheet with columns at other widths. */
const resized = (s: SheetModel, sizes: ReadonlyMap<number, number>): SheetModel => ({
  ...s,
  cols: new Map([
    ...s.cols,
    ...[...sizes].map(([col, size]) => {
      const was = s.cols.get(col) ?? { hidden: false, outline: 0, xf: null };
      return [col, { ...was, size }] as const;
    }),
  ]),
});

/** The columns of texts that run past the last one, each with the width its longest needs, in characters. */
function needsOf(model: WorkbookModel, s: SheetModel, texts: readonly CellModel[]): ReadonlyMap<number, number> {
  const out = new Map<number, number>();
  for (const c of texts) {
    const chars = (textPoints(model, c, shownText(c, model).shown) * widthOf(s, c.at.col)) / columnPoints(s, c.at.col);
    out.set(c.at.col, Math.min(WIDEST, Math.max(out.get(c.at.col) ?? 0, Math.ceil(chars) + 1)));
  }
  return out;
}

/** The sheet with those columns as wide as it has room for at `scale` beside the others, none narrower than it is. */
function roomy(model: WorkbookModel, s: SheetModel, needs: ReadonlyMap<number, number>, scale: number): { sheet: SheetModel; share: number } {
  const at = (share: number): SheetModel =>
    resized(s, new Map([...needs].map(([col, need]) => [col, Math.max(widthOf(s, col), Math.min(need, share))] as const)));
  let [share, most] = [0, WIDEST];
  while (share < most) {
    const mid = (share + most + 1) >> 1;
    if (printEstimate(model, at(mid)).bare.scale >= scale) share = mid;
    else most = mid - 1;
  }
  return { sheet: at(share), share };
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
function capped(model: WorkbookModel, s: SheetModel, last: number, cap: number): SheetModel {
  const sizes = new Map<number, number>();
  const need = new Map<number, number>();
  for (const r of s.cells.rowNumbers())
    for (const c of s.cells.row(r))
      if (isFilled(c) && c.input.kind !== "text" && c.cached?.kind !== "text")
        need.set(c.at.col, Math.max(need.get(c.at.col) ?? 0, shownText(c, model).shown.length + 2));
  for (let col = 1; col <= last; col++) {
    const size = Math.max(cap, need.get(col) ?? 0);
    const now = s.cols.get(col);
    if (now !== undefined && !now.hidden && widthOf(s, col) > size) sizes.set(col, size);
  }
  return resized(s, sizes);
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
  const runs: { at: CellAt; last: number; words: string }[] = [];
  if (cells.length === 0) return [];
  for (const c of cells.toSorted((x, y) => x.at.col - y.at.col || x.at.row - y.at.row)) {
    const words = [...(lookOf(model.styles, c.xf)?.words ?? []), "wrap"].join(" · ");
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

/** The lines of format.md that take `s` to `sheet`: its other widths, and `wrap` where a text is then too long. */
function lookLines(model: WorkbookModel, s: SheetModel, sheet: SheetModel, texts: ReadonlyMap<number, number>): string[] {
  const set = [...sheet.cols.keys()].filter((c) => widthOf(sheet, c) !== widthOf(s, c)).toSorted((a, z) => a - z);
  const widths = set.map((c) => `${columnLetters(c)} ${widthOf(sheet, c)}`).join(" · ");
  const long = longTexts(model, sheet, [...set, ...texts.keys()]);
  return [...(set.length === 0 ? [] : [`\`widths: ${widths}\``]), ...wrapLines(model, long)];
}

/** What sets the width, the charts past the last column named: alone where the cells without them print large enough. */
function widthCause(model: WorkbookModel, s: SheetModel, e: PrintEstimate): string {
  const past = chartsPast(model, s);
  if (past.length === 0) return causeOf(s, e);
  const named = past.map((c) => `chart ${c.chart} at ${formatA1(c.at, null)}`);
  const some = named.length <= NAMED ? listed(named) : `${named.slice(0, NAMED).join(", ")} and ${named.length - NAMED} more`;
  const cells = { ...s, charts: [] };
  const one = named.length === 1 ? "s" : "";
  const where = s.cells.count === 0 ? "" : `, past the last column of its cells, ${columnLetters(printEstimate(model, cells).bare.last)},`;
  return printsSmall(model, cells) === null
    ? `${some}${where} set${one} its width`
    : `${causeOf(cells, printEstimate(model, cells))}, and ${some} add${one} to it`;
}

/** Its print area's words, "prints only A1:F40". */
const areaOf = (s: SheetModel): string => pageSaid(s.print.page).get("area") ?? "";

/** The words that take the set-up of `s` in book.md to that of `to`, on the sheet's line. */
export function bookLine(s: SheetModel, to: SheetModel): string[] {
  const [was, now] = [s.print, to.print];
  const keys = now.titleCols?.last ?? 1;
  const sameRows = now.titleRows?.first === was.titleRows?.first && now.titleRows?.last === was.titleRows?.last;
  const words = [
    ...(now.fitWidth || !was.fitWidth ? [] : [`prints ${keys === 1 ? "column A" : `columns A to ${columnLetters(keys)}`} at the left of each page`]),
    ...(now.fitWidth && !was.fitWidth ? ["one page wide"] : []),
    ...(now.landscape && !was.landscape ? ["landscape"] : []),
    ...(now.page.tall === 1 && was.page.tall === null ? ["one page tall"] : []),
    ...(now.page.area === was.page.area ? [] : [areaOf(to)]),
    ...(now.titleRows === null || sameRows ? [] : [repeatWords(now.titleRows.first, now.titleRows.last)]),
  ];
  const off = [
    ...(was.fitWidth && !now.fitWidth ? ["one page wide"] : []),
    ...(was.page.tall !== null && now.page.tall === null ? [pageSaid(was.page).get("tall") ?? ""] : []),
    ...(now.page.area === was.page.area || was.page.area === null ? [] : [areaOf(s)]),
    ...(was.titleRows === null || sameRows ? [] : [repeatWords(was.titleRows.first, was.titleRows.last)]),
  ];
  const written = (xs: readonly string[]): string => `\` · ${xs.join(" · ")}\``;
  if (words.length === 0) return off.length === 0 ? [] : [`${written(off)} taken off its line in book.md`];
  return [`${written(words)}${off.length === 0 ? "" : ` in place of ${written(off)}`} on its line in book.md`];
}

/** The lines to write and the scale they come to, each chart printing whole; `drawn`: the charts drawn here (chart-near.ts). */
function wayOut(model: WorkbookModel, as: SheetModel, was: PrintEstimate, drawn: ReadonlySet<number>): string {
  const near = nearer(model, as, drawn);
  if (near?.away === "")
    return `with ${listed([chartWords(as, near.sheet), ...bookLine(as, near.sheet)].filter((x) => x !== ""))}, it prints at about ${printEstimate(model, near.sheet).scale}%`;
  const given = near?.sheet ?? as;
  const s = chartsWhole(model, given);
  const e = s === as ? was : printEstimate(model, s);
  const spilled = e.spill === null ? [] : [e.spill.at, ...e.spill.others].flatMap((x) => s.cells.get(x.row, x.col) ?? []);
  const needs = needsOf(model, s, spilled);
  const said = (sheet: SheetModel): string => {
    const to = chartsWhole(model, { ...sheet, charts: given.charts });
    const looks = lookLines(model, given, to, needs);
    const charts = chartWords(given, to);
    const how = [
      ...(near === null ? [] : [near.away]),
      ...(charts === "" ? [] : [charts]),
      ...(looks.length === 0 ? [] : [`${listed(looks)} under ## ${s.name} in format.md`]),
      ...bookLine(given, to),
    ];
    const { bare, fitWidth } = printEstimate(model, to);
    return `with ${listed(how)}, it prints ${fitWidth ? "" : `${bare.wide} pages across `}at about ${bare.scale}%`;
  };
  if (s !== as && printsSmall(model, s) === null) return said(s);
  if (e.spill !== null && e.bare.scale >= FAINT)
    for (const [scale, least] of [[100, UPRIGHT], [READABLE, TURNED]] as const) {
      const { sheet, share } = roomy(model, s, needs, scale);
      if (share >= least) return said(sheet);
    }
  const wide = resized(s, needs);
  for (const landscape of s.print.landscape ? [true] : [false, true]) {
    const page = { ...wide, print: { ...s.print, landscape } };
    const now = printEstimate(model, page);
    const cap = capOf(page, now);
    if (cap < (landscape ? TURNED : UPRIGHT)) continue;
    const sheet = capped(model, page, now.bare.last, cap);
    if (printEstimate(model, sheet).bare.scale < FAINT) continue;
    return said(sheet);
  }
  const keys = Math.max(1, s.frozen?.cols ?? 0);
  const print = { ...s.print, fitWidth: false, titleCols: { first: 1, last: keys } };
  return said({ ...resized(s, new Map([...needs].map(([c, n]) => [c, Math.max(widthOf(s, c), Math.min(n, UPRIGHT))] as const))), print });
}

/** What sets the size of a sheet its pages down hold small, and the change to its line in book.md that lets it print larger. */
function tallWayOut(model: WorkbookModel, s: SheetModel, e: PrintEstimate, drawn: ReadonlySet<number>): string {
  const tall = pageSaid(s.print.page).get("tall") ?? "";
  const turned = { ...s, print: { ...s.print, landscape: !s.print.landscape } };
  const whole = chartsWhole(model, turned);
  const t = printEstimate(model, whole);
  const cause = `its ${e.bottom} rows on ${tall.replace(/ tall$/u, " down")} set its size`;
  if (t.scale >= FAINT)
    return `${cause}; with \` · landscape\` ${s.print.landscape ? "taken off" : "added to"} its line in book.md${chartsToo(s, whole)}, it prints at about ${t.scale}%`;
  const free = { ...s, print: { ...s.print, page: { ...s.print.page, tall: null } } };
  const filled = filledPages(model, free);
  if (filled !== null) {
    const { area, pages, rows } = filled;
    const bottom = pages.first - 1 <= (s.print.page.tall ?? 1) ? area.bottom : rows.first - 1;
    const page = { ...s.print.page, area: formatA1({ ...area, bottom }, null) };
    const only = { ...s, print: { ...s.print, page } };
    const { scale } = printEstimate(model, only);
    if (scale >= FAINT)
      return `${cause}, and rows ${rows.first} to ${rows.last} hold no value yet; with ${bookLine(s, only).join("")}, it prints at about ${scale}%`;
  }
  const small = printsSmall(model, free) === "flag";
  const { sheet: to, words } = small ? { sheet: free, words: [] } : chartsPlaced(model, free, drawn);
  const f = printEstimate(model, to);
  const then = small ? `. Then ${widthCause(model, free, f)}; ${wayOut(model, free, f, drawn)}` : "";
  return `${cause}; with ${listed([...bookLine(s, to), ...words])}, it prints ${f.down} pages tall at about ${f.scale}%${then}`;
}

/** " and `at A38:E56` on chart 1's line in charts.md", for charts another set-up would cut; "" for none. */
function chartsToo(s: SheetModel, to: SheetModel): string {
  const words = chartWords(s, to);
  return words === "" ? "" : ` and ${words}`;
}

/**
 * The ⚑ line of a sheet that prints too small to read: its scale, `was` the one before the save where that was larger,
 * what sets its width, and the lines that make it readable. `began`: the book as it was first opened here, where known.
 */
export function smallPrint(model: WorkbookModel, s: SheetModel, was: number | null, began: WorkbookModel | null): string {
  const drawn = drawnSince(began, s);
  const e = printEstimate(model, s);
  const size = bodySize(model, s);
  const before = was === null || was <= e.scale ? "" : `, about ${was}% before this save`;
  const points = Math.max(1, Math.round((size * e.scale) / 100));
  const small = `⚑ ${s.name} prints too small to read: at about ${e.scale}% of its size${before}, its ${size} point text at about ${points}`;
  if (e.heldDown !== null) return `${small}. As it is, ${tallWayOut(model, s, e, drawn)}`;
  if (e.spill !== null && printsSmall(model, s) === "split")
    return `${small}; ${a1(e.spill.at)}'s text written in lines, as said above, makes it readable`;
  const alone = listAlone(model, s);
  const list = alone === null ? "" : `with ${bookLine(s, alone.sheet).join("")}, it prints at about ${alone.scale}%${withoutSaid(alone)}; or, to print all of it, `;
  return `${small}. As it is, ${widthCause(model, s, e)}; ${list}${wayOut(model, s, e, drawn)}`;
}
