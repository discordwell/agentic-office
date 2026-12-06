// What an insert finds in the base: the detected region or Excel table whose data rows it lands in, and whether it
// lands right after the last of them, where rule 6 grows every span of exactly those rows, a table with no totals row
// among them (parts/tables.ts). Rule 6 runs only on a region of high confidence; for one of low confidence the
// receipt notes range_not_widened with the call that widens each formula.
import type { SheetReceiptNote } from "@agentic-office/contracts";
import type { DraftRev, InsertLines } from "@agentic-office/types";
import { regionsOf } from "../regions/index.ts";
import type { Region, SheetModel, WorkbookModel } from "../sml/index.ts";
import type { Grow } from "./span.ts";
import type { Widened } from "./types.ts";

export interface Landing {
  /** The region the new lines join, whose formula columns and styles fill them. */
  readonly region: Region;
  /** Rule 6's span, when the insert lands right after the region's data on a high-confidence region. */
  readonly grow: Grow | null;
  /** The insert lands right after the data, on a low-confidence region: Excel's rule, and the notes. */
  readonly notWidened: boolean;
}

/** An Excel table takes every row inserted from its first data row to just after its last, and a column only inside
 * it, as its holder grows it (parts/tables.ts). */
function joined(r: Region, ins: InsertLines): boolean {
  if (r.source === "form") return false;
  const table = r.source === "excel_table";
  if (ins.axis === "cols")
    return ins.before > r.range.left && ins.before <= r.range.right + (table ? 0 : 1);
  // A table joins from just below its own first row: a headerless table's first row is a data row, and an insert there
  // moves the table rather than joining it.
  return ins.before > (table ? r.range.top : r.data.first) && ins.before <= r.data.last + 1;
}

/** The region an insert joins, or null: outside every region, or arm wb-noclass, a plain insert. */
export function landingOf(
  model: WorkbookModel,
  sheet: SheetModel,
  ins: InsertLines,
  classes: boolean,
): Landing | null {
  if (!classes) return null;
  const region = regionsOf(sheet, model).find((r) => joined(r, ins));
  if (region === undefined) return null;
  const end = ins.axis === "rows" && ins.before === region.data.last + 1;
  const high = region.confidence === "high";
  return {
    region,
    grow: end && high ? { first: region.data.first, last: region.data.last } : null,
    notWidened: end && !high,
  };
}

/** One range_not_widened note per formula cell rule 6 would have grown, with the set that widens it. */
export function notWidenedNotes(
  model: WorkbookModel,
  widened: readonly Widened[],
  draft: DraftRev,
): SheetReceiptNote[] {
  return widened.flatMap((w) => {
    const bang = w.at.lastIndexOf("!");
    if (w.cell === undefined || bang < 0) return [];
    const sheet = model.sheets.find((s) => s.key === w.cell?.sheet)?.name ?? w.at.slice(0, bang);
    return [
      {
        note: "range_not_widened",
        range: w.at,
        call: {
          tool: "sheet.set",
          input: {
            base: draft,
            sheet,
            cells: [{ at: w.at.slice(bang + 1), expect: w.from, value: w.to }],
          },
        },
      },
    ];
  });
}
