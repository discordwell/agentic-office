// Whether a sheet's regions, and the blocks its lines are laid out in, are where they were before a write. They are found
// by what kind of thing each cell holds, by its look and by the form of its formula: another number in a cell that held
// one moves none of them, and the sheet need not be looked through for it.
import { cellRowsApart, earlierSheets, madeOnce, once, rowPropsApart, type CellModel, type SheetModel, type StyleTable, type WorkbookModel } from "../sml/index.ts";
import type { RegionShape } from "./detect.ts";
import { isFilled, isHeading, kindOf, textOf } from "./grid.ts";
import { typingKind } from "./grid-rows.ts";
import { TOTAL_LABEL } from "./scan.ts";

/** All that is looked at in a cell but the number it holds. */
function lookedAt(c: CellModel | undefined, styles: StyleTable): string {
  if (c === undefined) return "";
  const text = c.cached?.kind === "text" ? c.cached.s : c.input.kind === "text" ? c.input.s : null;
  return JSON.stringify([
    isFilled(c),
    c.input.kind,
    c.cached?.kind,
    c.role,
    c.xf,
    c.formula?.storage,
    c.formula?.relative,
    kindOf(c, styles),
    typingKind(c, styles),
    isHeading(c, styles),
    text === null ? null : [textOf(c) === null, text.trimEnd().endsWith(":"), TOTAL_LABEL.test(text), TOTAL_LABEL.test(text.trim())],
  ]);
}

/** The rows under a row of numbers whose first cells tell whether it heads them (numbered.ts). */
const UNDER = 5;

/** Whether the cell is one of three side by side or more that hold whole numbers which count up, as numbers that head columns do. */
function countsUp(cells: readonly CellModel[], col: number): boolean {
  const whole = (at: number): number => {
    const v = cells.find((c) => c.at.col === at)?.cached;
    const n = v?.kind === "number" ? v.n : v?.kind === "text" && v.s.trim() !== "" ? Number(v.s) : NaN;
    return Number.isInteger(n) ? n : NaN;
  };
  const own = whole(col);
  let [first, last] = [col, col];
  while (whole(first - 1) === own - (col - first) - 1) first--;
  while (whole(last + 1) === own + (last - col) + 1) last++;
  return last - first >= 2;
}

/** What was found in a sheet: `counting` are the rows whose numbers count up and that were looked at for a heading. */
export interface Found {
  readonly shapes: readonly RegionShape[];
  readonly counting: ReadonlySet<number>;
}

function foundAlike(was: SheetModel, now: SheetModel, styles: StyleTable, { counting }: Found): boolean {
  const alike = (a: unknown, b: unknown): boolean => a === b || JSON.stringify(a) === JSON.stringify(b);
  if (was.kind !== now.kind || was.name !== now.name || was.cols !== now.cols || !alike(was.tables, now.tables) || !alike(was.merges, now.merges)) return false;
  if (rowPropsApart(was, now).some((row) => !alike(was.rows.get(row), now.rows.get(row)))) return false;
  return cellRowsApart(was, now).every((row) => {
    const [a, b] = [was.cells.row(row), now.cells.row(row)];
    const other = [...new Set([...a, ...b].map((c) => c.at.col))].filter((col) => !alike(was.cells.get(row, col), now.cells.get(row, col)));
    if (other.length === 0) return true;
    for (let r = row - UNDER; r <= row; r++) if (counting.has(r)) return false;
    return other.every((col) => lookedAt(was.cells.get(row, col), styles) === lookedAt(now.cells.get(row, col), styles) && !countsUp(b, col));
  });
}

/**
 * The nearest earlier state of the sheet that `found` tells something of and in which regions and blocks stand where they
 * stand now, with that; null for none.
 */
export function foundBefore<T>(now: SheetModel, model: WorkbookModel, found: (was: SheetModel, regions: Found) => T | undefined): T | null {
  const beside = [model.styles, model.date1904];
  for (const was of earlierSheets(now)) {
    const regions = madeOnce<Found>(was, "regions", beside);
    const known = regions === undefined ? undefined : found(was, regions);
    if (regions === undefined || known === undefined) continue;
    return once(now, "found alike", [was, model.styles], () => foundAlike(was, now, model.styles, regions)) ? known : null;
  }
  return null;
}
