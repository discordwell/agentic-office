// The edits a save's time ran out before.
import { goesLate, newLine, type SheetEdit } from "../../ao/xlsx/index.ts";

/** The edits a save's time ran out before, and the seconds it had. */
export interface Cut {
  readonly edits: readonly SheetEdit[];
  readonly seconds: number;
}
export const NONE_CUT: Cut = { edits: [], seconds: 0 };

/**
 * The edits no call sent in time: `late`, those of the calls the limit cut, and of all the save's `edits` those that
 * wait for an insert among them, the cells and notes of its new lines and the formulas, looks and rules of its sheet
 * that name lines as the insert leaves them.
 */
export function cutEdits(late: readonly SheetEdit[], edits: readonly SheetEdit[]): SheetEdit[] {
  const inserts = late.filter((e) => e.kind === "insert");
  const waits = (e: SheetEdit): boolean =>
    goesLate(e) &&
    inserts.some(
      (i) =>
        "sheet" in e &&
        i.sheet === e.sheet &&
        (!newLine(e) ||
          e.under === undefined ||
          (i.axis === e.under.axis && i.after === e.under.after) ||
          (i.axis === "rows" && i.after === e.under.row)),
    );
  return [...late, ...edits.filter(waits)];
}
