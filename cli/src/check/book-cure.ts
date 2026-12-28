// The page set-up that mends how a sheet prints: all on one page, or one page wide and as many down as it takes, as the
// page lies or turned, at a size that reads. Where no set-up alone keeps that size, a chart or a picture beside the
// table is first put under it, a text that runs on past the table is wrapped over it, or the widest columns are made
// narrower with their texts wrapped, as a save reckons them.
import { FAINT } from "@agentic-office/contracts";
import { chartsWhole, columnsCapped } from "@agentic-office/service/ao/xlsx";
import { printEstimate, type PrintEstimate } from "@agentic-office/service/core/printing";
import { isFilled } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1, type Area, type CellAt } from "@agentic-office/types";
import { isPicture } from "./book-laid.ts";
import { listed } from "./book-places.ts";
import { running, wrapWithin } from "./book-runs.ts";

/** The percent a print is brought to before a smaller one is taken. */
export const READS = 70;

/** How a sheet is to print, and what is changed on it first. */
export interface Cure {
  readonly sheet: SheetModel;
  readonly turned: boolean;
  readonly whole: boolean;
  /** Whether the page's set-up stays as it is, and what is changed first is all. */
  readonly asIs?: true;
  /** How the sheet prints as it is. */
  readonly from: SheetModel["print"];
  /** What to do before the set-up, with `of` after the things it names: "its", or whose they are. */
  readonly first: (of: string | null) => readonly string[];
}

/** The charts and pictures that a page's end cuts, by number, with the sheet's own breaks kept and without them. */
export const cutIn = (e: PrintEstimate): number[] =>
  e.charts.flatMap((c) => (c.pages.length > 1 || (c.down.length > 1 && e.brokenDown.every((down) => down.some((p) => p.last >= c.at.top && p.last < c.at.bottom))) ? [c.chart] : []));

const setTo = (s: SheetModel, landscape: boolean, tall: number | null): SheetModel => ({
  ...s,
  print: { ...s.print, fitWidth: true, landscape, page: { ...s.print.page, scale: null, wide: null, tall } },
});

/** The frames of `to` that stand elsewhere on `s`. */
function movedIn(s: SheetModel, to: SheetModel): readonly { readonly n: number; readonly at: Area }[] {
  const at = new Map(s.charts.map((c) => [c.n, c.at]));
  return to.charts.flatMap((c) => (c.at === null || (at.get(c.n)?.top === c.at.top && at.get(c.n)?.left === c.at.left) ? [] : [{ n: c.n, at: c.at }]));
}

/** "move its chart under the cells, to A30". */
function moves(gone: ReturnType<typeof movedIn>): Cure["first"] {
  const kinds = [gone.some((c) => !isPicture(c.n)) ? "chart" : "", gone.some((c) => isPicture(c.n)) ? "picture" : ""].filter((k) => k !== "");
  const what = listed(kinds.map((k) => (gone.length === 1 ? k : `${k}s`)));
  const cells = gone.map(({ at }) => formatA1({ ...at, bottom: at.top, right: at.left }, null));
  return (of) => (gone.length === 0 ? [] : [`move ${of === null ? "its" : "the"} ${what}${of === null ? "" : ` of ${of}`} under the cells, to ${listed(cells)}`]);
}

/** Where no column of texts keeps a width that reads at READS: the narrowest it is made, and the percent the sheet prints at then. */
const [NOTES, SMALLER] = [30, 60];

/** Texts named one by one. */
const NAMED = 3;
/** The width of a column of which the file says none, in digits. */
const PLAIN = 8;
/** The texts of a column wider than it is in `to` that no filled cell stops before the table's end: a heading over its columns reads best on its one line. */
function runningFree(s: SheetModel, to: SheetModel, col: number): string[] {
  const widths = Array.from({ length: Math.max(0, (s.used?.right ?? 0) - col + 1) }, (_, k) => to.cols.get(col + k)?.size ?? PLAIN);
  const [own = PLAIN, whole] = [widths[0], widths.reduce((a, b) => a + b, 0)];
  return s.cells.rowNumbers().flatMap((row) => {
    const c = s.cells.get(row, col);
    const long = c?.input.kind === "text" && c.formula === null ? c.input.s.length : 0;
    if (long <= own || long > whole) return [];
    const stopped = s.cells.row(row).some((x) => x.at.col > col && x.at.col <= col + Math.ceil(long / own) && isFilled(x));
    return stopped ? [] : [formatA1({ top: row, bottom: row, left: col, right: col }, null)];
  });
}

/** "make columns C and J 30 wide with the text wrapped": the columns of `s` that are narrower in `to`. */
function narrowed(s: SheetModel, to: SheetModel): Cure["first"] {
  const cols = [...to.cols].filter(([c, p]) => p.size !== (s.cols.get(c)?.size ?? null)).toSorted(([a], [b]) => a - b);
  const sizes = [...Map.groupBy(cols, ([, p]) => p.size)].map(([size, on]) => `${listed(on.map(([c]) => columnLetters(c)))} ${size}`);
  const one = cols.length === 1;
  const free = cols.flatMap(([c]) => runningFree(s, to, c));
  const but = free.length === 0 ? " and" : `, but for ${listed(free.length > NAMED ? [...free.slice(0, NAMED), `${free.length - NAMED} more`] : free)}, which run${free.length === 1 ? "s" : ""} on over empty cells, and with`;
  return (of) => [`make column${one ? "" : "s"} ${listed(sizes)} wide${of === null ? "" : ` in ${of}`} with the text wrapped${but} no height set on its rows`];
}

/** The sheet as it prints once the texts of `cells` take no more width than its table does. */
function wrapped(s: SheetModel, cells: readonly CellAt[]): SheetModel {
  const out = new Set(cells.map((c) => `${c.row},${c.col}`));
  const { get, row, rowNumbers } = s.cells;
  const there = (c: CellModel): boolean => !out.has(`${c.at.row},${c.at.col}`);
  return { ...s, cells: { count: s.cells.count - out.size, rowNumbers: () => rowNumbers.call(s.cells), row: (r) => row.call(s.cells, r).filter(there), get: (r, c) => (out.has(`${r},${c}`) ? undefined : get.call(s.cells, r, c)), same: () => undefined, srcOf: (c) => s.cells.srcOf(c) } };
}

/** The first set-up of those a person would try, as the page lies before turned, that cuts nothing and reads; else the first that reads; else one with its charts under the cells. */
function setUpOf(model: WorkbookModel, sheet: SheetModel): Cure | null {
  const as = sheet.print.landscape;
  const each = [[as, READS], [true, READS], [true, FAINT]] as const;
  const none: Cure["first"] = () => [];
  const tried = each.flatMap(([landscape, least]) =>
    [null, 1].flatMap((tall) => {
      const to = setTo(sheet, landscape, tall);
      const e = printEstimate(model, to);
      return e.scale < least ? [] : [{ sheet: to, turned: landscape && !as, whole: e.down === 1, from: sheet.print, first: none, cuts: cutIn(e).length }];
    }),
  );
  const alone = tried.find((c) => c.cuts === 0) ?? tried[0];
  if (alone !== undefined) return alone;
  for (const [landscape, least] of each) {
    const to = chartsWhole(model, setTo(sheet, landscape, null));
    const e = printEstimate(model, to);
    const gone = movedIn(sheet, to);
    // Programs end pages at different rows: of several frames over several pages one may be cut again.
    if (e.scale >= least && cutIn(e).length === 0 && (e.down === 1 || gone.length === 1)) return { sheet: to, turned: landscape && !as, whole: e.down === 1, from: sheet.print, first: moves(gone) };
  }
  return null;
}

/** What mends the pages of a sheet with the least change: a set-up; then its long texts wrapped over its table; then its widest columns narrower too. */
export function cureOf(model: WorkbookModel, sheet: SheetModel): Cure | null {
  const alone = setUpOf(model, sheet);
  if (alone !== null) return alone;
  const cells = running(printEstimate(model, { ...sheet, charts: [] }));
  const s = cells.length === 0 ? sheet : wrapped(sheet, cells);
  const last = printEstimate(model, { ...s, charts: [] }).bare.last;
  const wraps: Cure["first"] = (of) => (cells.length === 0 ? [] : [`${of === null ? "" : `in ${of} `}${wrapWithin(model, sheet, cells, last)}`]);
  const held = cells.length === 0 ? null : setUpOf(model, s);
  if (held !== null) return { ...held, first: (of) => [...held.first(of), ...wraps(of)] };
  const wide = setTo(s, true, null);
  const to = s.charts.length > 0 ? null : (columnsCapped(model, wide) ?? columnsCapped(model, wide, NOTES, SMALLER));
  return to === null ? null : { sheet: to, turned: !s.print.landscape, whole: false, from: s.print, first: (of) => [...narrowed(wide, to)(of), ...wraps(of)] };
}
