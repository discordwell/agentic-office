// The pages a sheet prints that hold no value: each page across and down of its print estimate (estimate.ts) on which
// no shown cell holds text, a number or a date, no long text runs on over empty cells and no chart lies, so it prints only fills, borders, a table's empty
// rows, formulas that show nothing, or the rows and columns repeated from the first page. Pages are numbered as Excel
// numbers them by default, down then across. A run of pages down that is empty on every page across is a band of rows
// with no value, from the value above it to the value below it or the sheet's last printed row; columns likewise.
// LibreOffice, and ao look with it, leaves out of print a page on which no cell holds a value or a formula and no chart
// lies: its fills, borders and formats, and the rows and columns repeated on it, are not what it prints a page for.
import type { CellAt } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { shownText } from "../regions/shown.ts";
import { printEstimate } from "./estimate.ts";
import { runsTo } from "./extent.ts";
import { holds } from "./measure.ts";

export interface Band {
  readonly first: number;
  readonly last: number;
}

export interface EmptyPages {
  /** The pages it prints, across times down. */
  readonly total: number;
  /** The pages that hold no value, by number. */
  readonly empty: readonly number[];
  /** The pages of `empty` that LibreOffice leaves out: no cell of them holds a value or a formula. */
  readonly undrawn: readonly number[];
  /** Rows with no value that make whole pages down empty, by number. */
  readonly rows: readonly Band[];
  /** Columns with no value that make whole pages across empty, by number. */
  readonly cols: readonly Band[];
  /** The cell whose text makes pages across past column `within`, and the column it reaches; null for none. */
  readonly spill: { readonly at: CellAt; readonly to: number; readonly within: number } | null;
}

/**
 * The bands of `spans` (pages down or across) that hold no value on any page of the other direction, each widened to
 * the values on either side of it: from the line after the last value before it to the line before the next, or `end`.
 */
function bands(
  spans: readonly Band[],
  blank: (k: number) => boolean,
  valued: ReadonlySet<number>,
  end: number,
): Band[] {
  const out: Band[] = [];
  const lines = [...valued].sort((a, b) => a - b);
  for (let k = 0; k < spans.length; k++) {
    if (!blank(k)) continue;
    let z = k;
    while (z + 1 < spans.length && blank(z + 1)) z++;
    const [from, to] = [spans[k]?.first ?? 1, spans[z]?.last ?? end];
    const before = lines.filter((l) => l < from).at(-1);
    const after = lines.find((l) => l > to);
    out.push({
      first: before === undefined ? 1 : before + 1,
      last: after === undefined ? end : after - 1,
    });
    k = z;
  }
  return out;
}

/** Whether LibreOffice prints pages that hold only rows `first` to `last`: a shown cell of them holds something or a
 * chart lies on them. */
export function drawsRows(sheet: SheetModel, first: number, last: number): boolean {
  for (const r of sheet.cells.rowNumbers()) {
    if (r < first || r > last || sheet.rows.get(r)?.hidden === true) continue;
    if (sheet.cells.row(r).some((c) => sheet.cols.get(c.at.col)?.hidden !== true && holds(c)))
      return true;
  }
  return sheet.charts.some((ch) => ch.at !== null && ch.at.top <= last && ch.at.bottom >= first);
}

export function emptyPages(model: WorkbookModel, sheet: SheetModel): EmptyPages {
  const e = printEstimate(model, sheet);
  const [across, down] = [e.across, e.rowsDown];
  const right = across.at(-1)?.last ?? 1;
  const indexOf = (spans: readonly Band[], at: number): number =>
    spans.findIndex((s) => at >= s.first && at <= s.last);
  const held = new Set<number>();
  // The pages LibreOffice draws: a cell of them holds something, a formula that shows nothing too, or a chart is on it.
  const drawn = new Set<number>();
  const [rows, cols] = [new Set<number>(), new Set<number>()];
  const hold = (top: number, left: number, bottom: number, rightmost: number): void => {
    for (let a = 0; a < across.length; a++)
      for (let d = 0; d < down.length; d++) {
        const [c, r] = [across[a], down[d]];
        if (c === undefined || r === undefined) continue;
        if (c.first <= rightmost && c.last >= left && r.first <= bottom && r.last >= top) {
          held.add(a * down.length + d + 1);
          drawn.add(a * down.length + d + 1);
        }
      }
  };
  for (const r of sheet.cells.rowNumbers()) {
    if (r > e.bottom || sheet.rows.get(r)?.hidden === true) continue;
    for (const c of sheet.cells.row(r)) {
      const col = c.at.col;
      if (sheet.cols.get(col)?.hidden === true || indexOf(across, col) < 0) continue;
      const page = indexOf(across, col) * down.length + indexOf(down, r) + 1;
      if (holds(c)) drawn.add(page);
      const shows =
        (c.input.kind === "formula" && c.cached === null) ||
        shownText(c, model).shown.trim() !== "";
      if (!shows) continue;
      held.add(page);
      rows.add(r);
      // Text shows on every page it runs onto over empty cells, whatever sets how far the sheet prints.
      const to = Math.min(runsTo(model, sheet, c), right);
      if (to > col) hold(r, col, r, to);
      for (let k = col; k <= to; k++) cols.add(k);
    }
  }
  for (const ch of sheet.charts) {
    if (ch.at === null) continue;
    hold(ch.at.top, ch.at.left, ch.at.bottom, ch.at.right);
    for (let r = ch.at.top; r <= Math.min(ch.at.bottom, e.bottom); r++) rows.add(r);
    for (let c = ch.at.left; c <= Math.min(ch.at.right, right); c++) cols.add(c);
  }
  const total = across.length * down.length;
  const empty = Array.from({ length: total }, (_, i) => i + 1).filter((n) => !held.has(n));
  const blank = (pages: (k: number) => number[]) => (k: number) =>
    pages(k).every((n) => !held.has(n));
  const downPages = (d: number): number[] => across.map((_, a) => a * down.length + d + 1);
  const acrossPages = (a: number): number[] => down.map((_, d) => a * down.length + d + 1);
  return {
    total,
    empty,
    undrawn: empty.filter((n) => !drawn.has(n)),
    rows: bands(down, blank(downPages), rows, e.bottom),
    cols: bands(across, blank(acrossPages), cols, right),
    spill: across.length > e.bare.wide ? e.spill : null,
  };
}
