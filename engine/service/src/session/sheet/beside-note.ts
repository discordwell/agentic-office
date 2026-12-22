// The receipt's note of cells of an added column that took the look of the table's cells beside them.
import type { SheetReceiptNote } from "@agentic-office/contracts";
import { formatA1 } from "@agentic-office/types";
import { cellThrough } from "../../core/refs/plan.ts";
import type { HolderChange } from "../../core/refs/types.ts";
import type { LookBeside } from "../../core/sheet-ops/added-looks.ts";
import { rangeText } from "../../core/sheet-ops/context.ts";
import type { WorkbookModel } from "../../core/sml/index.ts";

/** The note of cells that took the look beside them, where the batch's inserts and deletes leave them. */
export function besideNote(
  model: WorkbookModel,
  b: LookBeside,
  changes: readonly HolderChange[],
): SheetReceiptNote[] {
  const [at, like] = [b.at, b.like].map((r) => {
    const first = cellThrough({ sheet: r.sheet, row: r.top, col: r.left }, changes);
    const last = cellThrough({ sheet: r.sheet, row: r.bottom, col: r.right }, changes);
    return first === null || last === null
      ? null
      : { sheet: r.sheet, top: first.row, left: first.col, bottom: last.row, right: last.col };
  });
  if (at == null || like == null) return [];
  return [{ note: "look_beside", at: rangeText(model, at), like: formatA1(like, null) }];
}
