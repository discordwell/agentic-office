// What an insert finds in the base: the detected region or Excel table whose data rows it lands in, and whether it
// lands right after the last of them, or right under its header at the first, where rule 6 grows every span of exactly
// those rows, and at their end each of its header and them, a table with no totals row among them (parts/tables.ts). Rows inserted right above a row that totals the rows above it, a section's subtotal
// inside a region as much as the region's own total row, join those rows: rule 6 grows every span of exactly them.
// Rule 6 runs only on a table, on a region of high confidence and on one the insert's sender names; for any other the
// receipt notes range_not_widened with the call that widens each formula.
import type { SheetReceiptNote } from "@agentic-office/contracts";
import type { DraftRev, InsertLines } from "@agentic-office/types";
import { isCounted, regionsOf } from "../regions/index.ts";
import type { Region, SheetModel, WorkbookModel } from "../sml/index.ts";
import type { Grow } from "./span.ts";
import type { Widened } from "./types.ts";

export interface Landing {
  /** The region the new lines join, whose formula columns and styles fill them. */
  readonly region: Region;
  /** Rule 6's span, when the insert lands right after the data of a region that is surely one. */
  readonly grow: Grow | null;
  /** The span rule 6 would grow were the region surely one: Excel's rule, and the notes. */
  readonly notWidened: Grow | null;
}

/** An Excel table takes every row inserted from its first data row to just after its last, and a column only inside
 * it, as its holder grows it (parts/tables.ts). */
export function joined(r: Region, ins: InsertLines): boolean {
  if (r.source === "form") return false;
  const table = r.source === "excel_table";
  if (ins.axis === "cols")
    return ins.before > r.range.left && ins.before <= r.range.right + (table ? 0 : 1);
  // A table joins from just below its own first row, a region from just below its header: a headerless one's first
  // row is a data row, and an insert there moves the region rather than joining it.
  const top = table ? r.range.top : r.headerRow === null ? r.data.first : r.data.first - 1;
  return ins.before > top && ins.before <= r.data.last + 1;
}

/**
 * The rows first..row-1 when row `row` totals them: a formula cell of it reads a range of its own column, on its own
 * sheet, that ends right above it and starts higher.
 */
export function totalAbove(sheet: SheetModel, row: number): Grow | null {
  for (const c of sheet.cells.row(row)) {
    const f = c.formula;
    if (f == null || c.role !== "own") continue;
    for (const r of f.refs) {
      if (r.kind !== "range" || (r.sheet !== null && r.sheet !== sheet.key)) continue;
      const a = r.range;
      if (a.left === c.at.col && a.right === c.at.col && a.bottom === row - 1 && a.top < a.bottom)
        return { first: a.top, last: a.bottom };
    }
  }
  return null;
}

/** Whether rows inserted at a region's first data row go right under its header, its first data rows now. */
export const topOf = (r: Region, ins: InsertLines): boolean =>
  ins.axis === "rows" && r.headerRow !== null && ins.before === r.data.first;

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
  const { headerRow } = region;
  const { first, last } = region.data;
  // A span from the header row to the last data row, a name over the list or a lookup's, ends with the list as well.
  const header = end && headerRow === first - 1 ? { header: headerRow } : {};
  const data = end || topOf(region, ins) ? { first, last, ...header } : null;
  const total = ins.axis === "rows" ? totalAbove(sheet, ins.before) : null;
  // A total of the very rows the region holds, with the region's header over them.
  const span = total === null || (total.first === data?.first && total.last === data.last) ? data : total;
  // A table says itself which rows are its own, and a pivot table which it counts.
  const sure = region.confidence === "high" || region.source === "excel_table" || ins.ofList === true || isCounted(model, region);
  return { region, grow: sure ? span : null, notWidened: sure ? null : span };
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
