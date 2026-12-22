// Where a sheet's charts stand so that it prints with each whole. A chart to the right of the cells widens the page a
// sheet is fitted to, and one that a page ends in prints cut in two. One only cut keeps its columns, moved up to where
// the page ends or down to where the next begins. Any other goes under the cells, as large as it is as far as the page's
// columns go: right under them where it prints whole there, else with the sheet on one page down where that still reads,
// else from the first row of the next page.
import { FAINT } from "@agentic-office/contracts";
import { formatA1, type Area } from "@agentic-office/types";
import { columnPoints, printArea, printEstimate, type PrintEstimate } from "../../core/printing/index.ts";
import { isFilled } from "../../core/regions/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";

type Placed = PrintEstimate["charts"][number];

export const ROW_PT: number = 15;
/** Empty rows between the cells and a chart under them. */
const GAP = 1;

export const heightOf = (s: SheetModel, row: number): number => {
  const r = s.rows.get(row);
  return r?.hidden === true ? 0 : (r?.size ?? ROW_PT);
};

/** The last column a chart may reach: that of the sheet's cells where it prints one page wide, or of its first page unshrunk. */
function lastColumn(model: WorkbookModel, s: SheetModel): number {
  const free = printEstimate(model, { ...s, print: { ...s.print, fitWidth: false } }).across[0]?.last ?? 1;
  return s.print.fitWidth ? Math.max(free, printEstimate(model, { ...s, charts: [] }).bare.last) : free;
}

/** The charts past the sheet's cells, and past what a page takes unshrunk, that make a sheet one page wide print smaller. */
export function chartsPast(model: WorkbookModel, s: SheetModel): readonly Placed[] {
  if (s.charts.length === 0) return [];
  const e = printEstimate(model, s);
  if (!e.fitWidth || printEstimate(model, { ...s, charts: [] }).scale <= e.scale) return [];
  const last = lastColumn(model, s);
  return e.charts.filter((c) => c.at.right > last);
}

/** The first row a page down ends at inside `at`, as Excel for Mac lays the pages and as others do; none for a whole one. */
const endsIn = (e: PrintEstimate, at: Area): number[] =>
  e.laidDown.flatMap((pages) => pages.find((p) => p.last >= at.top && p.last < at.bottom)?.last ?? []);

/** Whether a page ends in a chart, across or down. */
export const isCut = (e: PrintEstimate, c: Placed): boolean => c.pages.length > 1 || endsIn(e, c.at).length > 0;

/** The cells of `to` from `top` and `left` on as large as `at` is on `s`, no further than column `last`. */
export function moved(s: SheetModel, at: Area, top: number, left: number, last: number, to: SheetModel = s): Area {
  const sum = (from: number, to: number, size: (k: number) => number): number => {
    let n = 0;
    for (let k = from; k <= to; k++) n += size(k);
    return n;
  };
  const width = sum(at.left, at.right, (c) => columnPoints(s, c));
  const height = sum(at.top, at.bottom, (r) => heightOf(s, r));
  let [right, bottom] = [left, top];
  while (right < last && sum(left, right, (c) => columnPoints(to, c)) + columnPoints(to, right + 1) / 2 <= width) right++;
  while (sum(top, bottom, (r) => heightOf(to, r)) < height) bottom++;
  return { top, left, bottom, right };
}

/** The first column that holds something. */
function firstColumn(s: SheetModel): number {
  const cols = s.cells.rowNumbers().flatMap((r) => s.cells.row(r).find(isFilled)?.at.col ?? []);
  return cols.reduce((a, b) => Math.min(a, b), cols[0] ?? 1);
}

export const withChart = (s: SheetModel, n: number, at: Area): SheetModel => ({
  ...s,
  charts: s.charts.map((c) => (c.n === n ? { ...c, at } : c)),
});

/** Pages tried for a chart, as programs lay them at different rows, before it is made as short as the first of them. */
const TRIES = 3;

/** `at`, or where a page ends in it the same cells from the first row of the next page that takes them whole. */
function onOnePage(model: WorkbookModel, s: SheetModel, n: number, at: Area): Area {
  let [here, short] = [at, at];
  for (let k = 0; k <= TRIES; k++) {
    const ends = endsIn(printEstimate(model, withChart(s, n, here)), here);
    if (ends.length === 0) return here;
    if (k === 1) short = { ...here, bottom: Math.min(...ends) };
    here = moved(s, at, Math.max(...ends) + 1, at.left, at.right);
  }
  return short;
}

/** Whether `at` covers no cell that holds something and no chart but `n`. */
function clear(s: SheetModel, n: number, at: Area): boolean {
  const meets = (b: Area): boolean => at.left <= b.right && b.left <= at.right && at.top <= b.bottom && b.top <= at.bottom;
  if (s.charts.some((c) => c.n !== n && c.at !== null && meets(c.at))) return false;
  return !s.cells.rowNumbers().some((r) => r >= at.top && r <= at.bottom && s.cells.row(r).some((c) => c.at.col >= at.left && c.at.col <= at.right && isFilled(c)));
}

/** The sheet with chart `n` whole in the columns it stands in: up to where the page ends in it, else from the next page's first row. */
function besideWhole(model: WorkbookModel, s: SheetModel, n: number, at: Area): SheetModel {
  const ends = endsIn(printEstimate(model, s), at);
  let up = at;
  while (up.top > 1 && up.bottom > Math.min(...ends)) up = moved(s, at, up.top - 1, at.left, at.right);
  for (const to of [up, onOnePage(model, s, n, at)]) {
    const x = withChart(s, n, to);
    if (clear(s, n, to) && endsIn(printEstimate(model, x), to).length === 0) return x;
  }
  return s;
}

/** The sheet with charts `ns` under its cells and the charts that stay, one under the other, none past column `last`. */
function under(model: WorkbookModel, s: SheetModel, ns: ReadonlySet<number>, last: number, whole: boolean): SheetModel {
  const cells = s.cells.count === 0 ? -GAP : printEstimate(model, { ...s, charts: [] }).bottom;
  const stay = s.charts.flatMap((c) => (c.at === null || ns.has(c.n) ? [] : [c.at.bottom]));
  let top = Math.max(cells, ...stay) + GAP + 1;
  let out: SheetModel = { ...s, charts: s.charts.filter((c) => !ns.has(c.n)) };
  const first = firstColumn(s);
  for (const c of s.charts) {
    if (c.at === null || !ns.has(c.n)) continue;
    const at = moved(s, c.at, top, c.at.right <= last ? c.at.left : first, last);
    out = { ...out, charts: [...out.charts, { ...c, at }] };
    if (whole) out = withChart(out, c.n, onOnePage(model, out, c.n, at));
    top = (out.charts.at(-1)?.at?.bottom ?? top) + GAP + 1;
  }
  return { ...out, charts: out.charts.toSorted((a, b) => a.n - b.n) };
}

/** The sheet with each chart that a page would cut, and with `widest` each that widens its one page, where it prints whole. */
export function chartsWhole(model: WorkbookModel, given: SheetModel, widest = true): SheetModel {
  if (given.charts.length === 0 || printArea(given) !== null) return given;
  const past = new Set((widest ? chartsPast(model, given) : []).map((c) => c.chart));
  const cut = (x: PrintEstimate): Placed[] => x.charts.filter((c) => isCut(x, c));
  const s = cut(printEstimate(model, given))
    .filter((c) => !past.has(c.chart) && c.pages.length === 1)
    .reduce((x, c) => besideWhole(model, x, c.chart, c.at), given);
  const e = printEstimate(model, s);
  const ns = new Set([...past, ...cut(e).map((c) => c.chart)]);
  if (ns.size === 0) return s;
  const cells = printEstimate(model, { ...s, charts: [] });
  const last = lastColumn(model, s);
  const { tall } = s.print.page;
  const down = (pages: number | null): SheetModel => ({ ...s, print: { ...s.print, page: { ...s.print.page, tall: pages } } });
  const reads = (x: SheetModel): boolean => {
    const p = printEstimate(model, x);
    return cut(p).length === 0 && p.scale >= Math.min(FAINT, cells.scale);
  };
  const plain = under(model, s, ns, last, false);
  if (reads(plain)) return plain;
  if (widest && tall === null && e.fitWidth && cells.down === 1 && cells.scale >= FAINT) {
    const one = under(model, down(1), ns, last, false);
    if (reads(one)) return one;
  }
  return under(model, down(null), ns, last, true);
}

/** The words that move the charts of `s` to where they stand in `to`, as "`at A38:E56` on chart 1's line in charts.md"; "" for none. */
export function chartWords(s: SheetModel, to: SheetModel): string {
  const lines = to.charts.flatMap((c) => {
    const was = s.charts.find((x) => x.n === c.n)?.at ?? null;
    if (c.at === null || was === null || formatA1(was, null) === formatA1(c.at, null)) return [];
    return [`\`at ${formatA1(c.at, null)}\` on chart ${c.n}'s line`];
  });
  return lines.length < 2 ? lines.map((l) => `${l} in charts.md`).join("") : `${lines.slice(0, -1).join(", ")} and ${lines.at(-1) ?? ""} in charts.md`;
}
