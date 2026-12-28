// The cells of a protected sheet that its owner left open: those whose own look, or their row's or column's, is not
// locked, and the ranges that Allow Edit Ranges names with no password. Whoever opens the file in Excel can write them.
import type { Area, XfIndex } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";

type Run = { left: number; right: number };

/** Whether a protected sheet leaves a cell open. */
export function isFree(model: WorkbookModel, sheet: SheetModel, row: number, col: number): boolean {
  if (sheet.openRanges.some((a) => a.top <= row && row <= a.bottom && a.left <= col && col <= a.right)) return true;
  const xf: XfIndex | null = sheet.cells.get(row, col)?.xf ?? sheet.rows.get(row)?.xf ?? sheet.cols.get(col)?.xf ?? null;
  return xf !== null && model.styles.xf(xf)?.protection.locked === false;
}

/** Whether it leaves every cell of an area open. */
export function allFree(model: WorkbookModel, sheet: SheetModel, a: Area): boolean {
  for (let row = a.top; row <= a.bottom; row++) for (let col = a.left; col <= a.right; col++) if (!isFree(model, sheet, row, col)) return false;
  return true;
}

/** The open cells that the file holds, in rectangles from the top, and the open ranges. */
export function freeCells(model: WorkbookModel, sheet: SheetModel): Area[] {
  const out: Area[] = [...sheet.openRanges];
  const named = (row: number, col: number): boolean => sheet.openRanges.some((a) => a.top <= row && row <= a.bottom && a.left <= col && col <= a.right);
  const growing = new Map<string, { -readonly [K in keyof Area]: Area[K] }>();
  for (const row of sheet.cells.rowNumbers()) {
    let run: Run | null = null;
    const runs: Run[] = [];
    for (const { at } of sheet.cells.row(row)) {
      if (named(row, at.col) || !isFree(model, sheet, row, at.col)) run = null;
      else if (run !== null && run.right + 1 === at.col) run.right = at.col;
      else runs.push((run = { left: at.col, right: at.col }));
    }
    for (const r of runs) {
      const above = growing.get(`${r.left}:${r.right}`);
      if (above !== undefined && above.bottom === row - 1) above.bottom = row;
      else {
        const area = { top: row, bottom: row, ...r };
        growing.set(`${r.left}:${r.right}`, area);
        out.push(area);
      }
    }
  }
  return out.toSorted((a, b) => a.top - b.top || a.left - b.left);
}
