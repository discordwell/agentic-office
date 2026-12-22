// Where a new column's header and formula go: on the header row and the data rows of the block it joins, or, put in
// right beside one, before its first column or after an Excel table's last, on that block's. What no row takes, and a
// number format Excel cannot read, refuses the insert: made without it, the column would say nothing of what is left out.
import type { RefusalReason } from "@agentic-office/contracts";
import type { InsertLines } from "@agentic-office/types";
import { regionsOf } from "../regions/index.ts";
import { formatProblem } from "../sheet-ops/format.ts";
import type { Region, SheetModel, WorkbookModel } from "../sml/index.ts";
import { timesNamed } from "./column-formula.ts";
import { invalid } from "./guards.ts";
import { joined } from "./widen.ts";

/** Whether a new column is one of an Excel table's own, whose header cell its column list names (fill.ts headed). */
export const inTable = (r: Region, ins: InsertLines): boolean => r.source === "excel_table" && joined(r, ins);

/**
 * The blocks a new column joins, else those it stands right beside, the one its header and formula go on first: of
 * tables one under the other, the one whose first data row the formula names, else the first of them.
 */
export function columnBlocks(model: WorkbookModel, sheet: SheetModel, ins: InsertLines): readonly Region[] {
  const all = regionsOf(sheet, model);
  const joins = all.filter((r) => joined(r, ins));
  const beside = (r: Region): boolean => ins.before === r.range.left || ins.before === r.range.right + 1;
  const near = joins.length > 0 ? joins : all.filter((r) => r.source !== "form" && beside(r));
  const { formula } = ins;
  if (near.length < 2 || formula === undefined) return near;
  const named = new Map(near.map((r) => [r, timesNamed(formula, sheet.name, r.data.first)]));
  return near.toSorted((a, b) => (named.get(b) ?? 0) - (named.get(a) ?? 0));
}

/** What of a new column's header, formula and number format the sheet cannot take; `r` is the block they go on. */
export function partsProblem(ins: InsertLines, r: Region | null, index: number): RefusalReason | null {
  if (ins.axis !== "cols") return null;
  const bad = ins.numberFormat === undefined ? null : formatProblem(ins.numberFormat);
  if (bad !== null)
    return invalid(
      `ops[${index}].numberFormat`,
      `${ins.numberFormat} is no number format (${bad.problem} at character ${bad.position})`,
      "write a code such as $#,##0",
    );
  const { header, formula } = ins;
  const parts = [...(header === undefined ? [] : ["header"]), ...(formula === undefined ? [] : ["formula"])];
  if (parts.length === 0) return null;
  const no = (part: string, what: string): RefusalReason =>
    invalid(
      `ops[${index}].${part}`,
      what,
      `insert the column with no ${part} and write the cells on their own lines`,
    );
  const both = parts.join(" and ");
  if (r === null) return no(both, `no rows of a table stand beside the new column to take its ${both}`);
  if (header !== undefined && r.headerRow === null && !inTable(r, ins))
    return no("header", `the table beside the new column, ${r.id}, has no header row to take its header`);
  if (formula !== undefined && r.data.last < r.data.first)
    return no("formula", `the table beside the new column, ${r.id}, has no rows of data to take its formula`);
  return null;
}
