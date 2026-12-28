// Where a cell written on a line of its own reads after the save lays the folder out again: a block takes in a cell
// written in its rows, and a range line one written beside it with its formula, so the cell's old line is gone. The
// receipt says which line holds it now, so the next edit goes there.
import {
  blockOf,
  cellKey,
  rowKey,
  type SheetEdit,
  type SheetLayout,
} from "@agentic-office/service/ao/xlsx";
import { formatA1, parseA1 } from "@agentic-office/types";
import type { WorkbookLayout } from "@agentic-office/service/folder/xlsx";

/** Cells named one by one in a line; past this many the rest are counted. */
const NAMED = 3;

/** The line of `now` that holds the cell, when it is not a cell line of its own: "the line of row 6 …". */
function holder(now: SheetLayout, row: number, col: number): string | null {
  if (now.entries.get(cellKey(row, col))?.kind === "cell") return null;
  const b = blockOf(now.blocks, row);
  if (b !== undefined && col >= b.left && col <= b.right && now.entries.has(rowKey(row)))
    return `their rows' lines in the block ${formatA1(b, null)}`;
  for (const e of now.entries.values())
    if (
      e.kind === "range" &&
      row >= e.area.top &&
      row <= e.area.bottom &&
      col >= e.area.left &&
      col <= e.area.right
    )
      return `the range line ${e.key}`;
  return null;
}

/** Whether the cell was on a line of its own, or none, at the layout the save went from. */
function ownLine(was: SheetLayout, row: number, col: number): boolean {
  const b = blockOf(was.blocks, row);
  return b === undefined || col < b.left || col > b.right;
}

/** Each line that now holds cells a save wrote on lines of their own, with those cells. */
export function wentInto(
  before: WorkbookLayout,
  after: WorkbookLayout,
  written: readonly SheetEdit[],
): string[] {
  const moved = new Set(
    written.flatMap((e) => (e.kind === "insert" || e.kind === "delete" ? [e.sheet] : [])),
  );
  const into = new Map<string, string[]>();
  for (const e of written) {
    if (e.kind !== "set" || e.value === null || moved.has(e.sheet)) continue;
    const [was, now] = [before.sheets.get(e.from.file), after.sheets.get(e.from.file)];
    const p = parseA1(e.at);
    if (was === undefined || now === undefined || !p.ok) continue;
    const { top: row, left: col } = p.range;
    if (!ownLine(was, row, col)) continue;
    const where = holder(now, row, col);
    if (where === null) continue;
    const cells = into.get(where);
    if (cells === undefined) into.set(where, [e.at]);
    else cells.push(e.at);
  }
  return [...into].map(([where, cells]) => {
    const named =
      cells.length <= NAMED
        ? cells.join(", ")
        : `${cells.slice(0, NAMED).join(", ")} and ${cells.length - NAMED} more`;
    const line = cells.length === 1 ? where.replace("their rows' lines", "its row's line") : where;
    return `${named} now ${cells.length === 1 ? "reads" : "read"} in ${line}, which took ${cells.length === 1 ? "it" : "them"} in: edit ${cells.length === 1 ? "it" : "them"} there`;
  });
}
