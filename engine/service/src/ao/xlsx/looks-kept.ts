// Whether a cell of the saved workbook has the look it had before the save, which only wrote its value: a total's bold
// or a heading's, given in an earlier save or by the file's author, is no slip of this one, and naming the cell unlike
// its column, with the line that takes its look off, would undo it. An empty cell with no look of its own had none to keep.
import type { XfIndex } from "@agentic-office/types";
import { isFilled } from "../../core/regions/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { mapped } from "./changed.ts";
import type { SheetEdit } from "./edits.ts";
import { linesMoved } from "./lines-moved.ts";
import { wordsOfClass } from "./looks.ts";

/** Whether a cell of the saved workbook, by its sheet's name and address there, has the look it had before the save. */
export type LooksKept = (sheet: string, row: number, col: number) => boolean;

/** The line of the save's base that is line `now` after its inserts and deletes; null for a new one. */
function origin(now: number, axis: "rows" | "cols", moves: readonly SheetEdit[]): number | null {
  let [added, taken] = [0, 0];
  for (const m of moves) {
    if (m.kind === "insert") added += m.count;
    if (m.kind === "delete") taken += m.last - m.first + 1;
  }
  for (let n = Math.max(1, now - added); n <= now + taken; n++)
    if (mapped(n, axis, moves) === now) return n;
  return null;
}

export function looksKept(
  before: WorkbookModel,
  after: WorkbookModel,
  written: readonly SheetEdit[],
  named: (sheet: string) => string,
): LooksKept {
  const look = (m: WorkbookModel, xf: XfIndex): string => {
    const c = m.styles.classOf(xf);
    return c === undefined ? "" : wordsOfClass(c, m.styles.classOf(0 as XfIndex)).join(" · ");
  };
  const was = new Map<string, SheetModel>(before.sheets.map((s) => [named(s.name), s]));
  return (sheet, row, col) => {
    const s = was.get(sheet);
    const now = after.sheets.find((x) => x.name === sheet)?.cells.get(row, col);
    if (s === undefined || now === undefined) return false;
    const moves = linesMoved(written, s.name);
    const [r, c] = [origin(row, "rows", moves), origin(col, "cols", moves)];
    const cell = r === null || c === null ? undefined : s.cells.get(r, c);
    return cell !== undefined && (cell.xf !== 0 || isFilled(cell)) && look(before, cell.xf) === look(after, now.xf);
  };
}
