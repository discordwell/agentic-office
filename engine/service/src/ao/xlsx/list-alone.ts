// A sheet whose list prints too small for what stands beside it past an empty column, as a block of settings or a key:
// with a print area on the list alone the list prints on one page across in a size that reads, and what stands beside
// it, which a reader of the print seldom needs, does not print. The cells left out are named, as only the person can
// say that they are not wanted.
import { FAINT } from "@agentic-office/contracts";
import { formatA1, type Area } from "@agentic-office/types";
import { printEstimate, runsTo } from "../../core/printing/index.ts";
import { isFilled } from "../../core/regions/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { tablesIn } from "./side-lists.ts";

/** The list holds at least this many times the cells of all that stands beside it, which is then no list to print too. */
const MAIN = 4;
/** The scale to reach for before the page is turned. */
const READABLE = 70;

export interface Alone {
  /** The sheet one page wide with a print area on its list. */
  readonly sheet: SheetModel;
  readonly scale: number;
  /** The ranges that do not print then, "M4:N7". */
  readonly without: readonly string[];
}

/** The filled cells of a table's columns: their range, and how many they are. */
function filledOf(s: SheetModel, cols: readonly number[]): { readonly area: Area; readonly count: number } {
  let [top, bottom, count] = [Infinity, 0, 0];
  for (const r of s.cells.rowNumbers()) {
    const filled = s.cells.row(r).filter((c) => isFilled(c) && cols.includes(c.at.col)).length;
    if (filled === 0) continue;
    [top, bottom, count] = [Math.min(top, r), Math.max(bottom, r), count + filled];
  }
  return { area: { top, bottom, left: Math.min(...cols), right: Math.max(...cols) }, count };
}

/** The sheet with its list alone in print, where an empty column parts it from the rest and that makes it read. */
export function listAlone(model: WorkbookModel, s: SheetModel): Alone | null {
  if (s.used === null || s.print.page.area !== null) return null;
  const used = { top: 1, bottom: s.used.bottom, left: s.used.left, right: s.used.right };
  const tables = tablesIn(s, { ...used, data: { first: 1, last: used.bottom } }).map((cols) => filledOf(s, cols));
  const [list, ...rest] = tables.toSorted((a, b) => b.count - a.count);
  if (list === undefined || rest.length === 0 || list.count < MAIN * rest.reduce((n, t) => n + t.count, 0)) return null;
  const { left, right, bottom } = list.area;
  const area = { top: left === used.left ? 1 : list.area.top, bottom, left: left === used.left ? 1 : left, right };
  const holds = (a: Area): boolean => a.top >= area.top && a.bottom <= bottom && a.left >= area.left && a.right <= right;
  const runsOut = s.cells.rowNumbers().some((r) =>
    s.cells.row(r).some((c) => c.at.col >= left && c.at.col <= right && isFilled(c) && runsTo(model, s, c) > right),
  );
  if (runsOut || !s.charts.every((c) => c.at !== null && holds(c.at))) return null;
  const page = { ...s.print.page, area: formatA1(area, null) };
  const tried = (s.print.landscape ? [true] : [false, true]).map((landscape) => {
    const sheet = { ...s, print: { ...s.print, fitWidth: true, landscape, titleCols: null, page } };
    return { sheet, scale: printEstimate(model, sheet).scale };
  });
  const best = tried.find((x) => x.scale >= READABLE) ?? tried.find((x) => x.scale >= FAINT);
  if (best === undefined || (s.print.fitWidth && best.scale <= printEstimate(model, s).scale)) return null;
  const without = rest.map((t) => t.area).toSorted((a, b) => a.left - b.left).map((a) => formatA1(a, null));
  return { ...best, without };
}

/** ", without M4:N7, which stands beside the list": what a print of the list alone leaves out. */
export const withoutSaid = ({ without }: Alone): string =>
  `, without ${without.join(" and ")}, which ${without.length === 1 ? "stands" : "stand"} beside the list`;
