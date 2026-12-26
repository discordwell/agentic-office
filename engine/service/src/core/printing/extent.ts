// How far a sheet prints: the last column and row with something on them, and the text that runs furthest past its own
// column over the empty cells after it. A print area the sheet names wins.
import { MAX_COLS, parseA1, type CellAt } from "@agentic-office/types";
import { shownText } from "../regions/shown.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/index.ts";
import { columnPoints, holds, textPoints } from "./measure.ts";

/** How far right an unwrapped text runs over the empty cells after it; its own column when it does not. */
export function runsTo(model: WorkbookModel, sheet: SheetModel, c: CellModel): number {
  const cls = model.styles.classOf(c.xf);
  const align = cls?.align.horizontal ?? null;
  if (cls?.align.wrap === true || (align !== null && align !== "left" && align !== "general"))
    return c.at.col;
  if (c.input.kind !== "text" && c.cached?.kind !== "text") return c.at.col;
  // Beside a cell that holds something it runs nowhere, however long it is: most cells of a list are not measured.
  if (holds(sheet.cells.get(c.at.row, c.at.col + 1))) return c.at.col;
  if (
    sheet.merges.some(
      (m) => c.at.row >= m.top && c.at.row <= m.bottom && c.at.col >= m.left && c.at.col <= m.right,
    )
  )
    return c.at.col;
  const need = textPoints(model, c, shownText(c, model).shown);
  let col = c.at.col;
  let have = columnPoints(sheet, col);
  while (have < need && col < MAX_COLS && !holds(sheet.cells.get(c.at.row, col + 1)))
    have += columnPoints(sheet, ++col);
  return col;
}

/** A cell whose text runs past its own column, and the column it reaches. */
export interface Run {
  readonly at: CellAt;
  readonly to: number;
}

export interface Extent {
  /** The first column printed: 1, or a print area's left. */
  readonly left: number;
  readonly right: number;
  /** The last column printed if no text ran past its cell. */
  readonly bare: number;
  /** The first row printed: 1, or a print area's top. */
  readonly top: number;
  readonly bottom: number;
  /** The rows printed, first to last: one run, or those of each range of a print area, which starts a page. */
  readonly parts: readonly { readonly first: number; readonly last: number }[];
  /** The text that runs furthest past the last value, the last column without it, and the others that run past that. */
  readonly spill: (Run & { readonly within: number; readonly others: readonly Run[] }) | null;
}

const RANGE = /^[A-Z]+\d+(?::[A-Z]+\d+)?$/u;

/**
 * The sheet's own print area, when it is one range of cells, not whole rows or columns, or several of the same columns
 * one under the other; Excel prints only that, each range on pages of its own.
 */
export function printArea(sheet: SheetModel): Extent | null {
  const ranges = (sheet.print.page.area ?? "").split(/,\s*/u).map((r) => (RANGE.test(r) ? parseA1(r) : null));
  const at = ranges.flatMap((r) => (r?.ok === true ? [r.range] : []));
  const [first, last] = [at[0], at.at(-1)];
  if (first === undefined || last === undefined || at.length < ranges.length) return null;
  const { left, right } = first;
  const down = at.every((r, k) => r.left === left && r.right === right && r.top > (at[k - 1]?.bottom ?? 0));
  if (!down) return null;
  const parts = at.map((r) => ({ first: r.top, last: r.bottom }));
  return { left, right, bare: right, top: first.top, bottom: last.bottom, parts, spill: null };
}

/** The last column and row printed: cells, merges and charts, and text as far as it runs; a print area wins. */
export function extentOf(model: WorkbookModel, sheet: SheetModel): Extent {
  const area = printArea(sheet);
  if (area !== null) return area;
  let right = 1;
  let bottom = 1;
  let valued = 1;
  let spill: Run | null = null;
  const runs: Run[] = [];
  for (const r of sheet.cells.rowNumbers())
    for (const c of sheet.cells.row(r)) {
      right = Math.max(right, c.at.col);
      bottom = Math.max(bottom, r);
      if (!holds(c)) continue;
      valued = Math.max(valued, c.at.col);
      const to = runsTo(model, sheet, c);
      if (to > c.at.col) runs.push({ at: c.at, to });
      if (to > (spill?.to ?? c.at.col)) spill = { at: c.at, to };
    }
  for (const m of sheet.merges)
    [right, bottom] = [Math.max(right, m.right), Math.max(bottom, m.bottom)];
  for (const ch of sheet.charts)
    if (ch.at !== null)
      [right, bottom] = [Math.max(right, ch.at.right), Math.max(bottom, ch.at.bottom)];
  const far = Math.max(right, spill?.to ?? 1);
  const others = runs.filter((x) => x.to > right && x.at !== spill?.at);
  return {
    left: 1,
    right: far,
    bare: right,
    top: 1,
    bottom,
    parts: [{ first: 1, last: bottom }],
    spill:
      spill !== null && spill.to > valued && spill.to === far
        ? { ...spill, within: right, others }
        : null,
  };
}
