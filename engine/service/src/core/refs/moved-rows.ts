// The rows to look at in a sheet that the changes of a batch or a turn went through: all but those that they only moved.
import type { DraftCoordinates } from "@agentic-office/contracts";
import type { SheetKey } from "@agentic-office/types";
import { once, rowsApart, rowsMoved, type Apart, type SheetModel, type Through, type WorkbookModel } from "../sml/index.ts";
import { shiftLine } from "./span.ts";

type Changes = readonly Pick<DraftCoordinates, "shifts" | "renames" | "removed">[];

/** The rows of a sheet through the changes, one after the other. */
function through(sheet: SheetKey, changes: Changes): Through {
  const shifts = changes.flatMap((c) => c.shifts).filter((s) => s.sheet === sheet);
  return (row) => {
    let at: number | null = row;
    for (const s of shifts) at = at === null ? null : shiftLine(at, s);
    return at;
  };
}

/** Of two states of a workbook that the changes lie between, the rows of a sheet that the other does not hold as these leave them. */
export function rowsToCompare(was: WorkbookModel, now: WorkbookModel, key: SheetKey, changes: Changes): Apart {
  const [a, b] = [was, now].map((m) => m.sheets.find((s) => s.key === key));
  const all = (s: SheetModel | undefined): readonly number[] => s?.cells.rowNumbers() ?? [];
  const shifts = changes.flatMap((c) => c.shifts);
  if (a === undefined || b === undefined || changes.some((c) => c.renames.length + c.removed.length > 0) || shifts.some((s) => s.axis !== "row")) return { was: all(a), now: all(b) };
  if (shifts.length === 0) return rowsApart(a.cells, b.cells);
  return once(b.cells, "moved", [a.cells, JSON.stringify(shifts)], () => rowsMoved(a, b, was, (sheet) => through(sheet, changes)));
}
