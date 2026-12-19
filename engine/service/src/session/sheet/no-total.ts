// Rows inserted where no total takes them in: a formula totals a range of the sheet that ends right above them, and
// the insert did not grow it, as the row below them is no total of the rows above (core/refs/widen.ts). Excel leaves
// such a range as it was; the receipt says the rows are in no total, with the range that would count them.
import { formatA1, quoteSheet } from "@agentic-office/types";
import type { HolderChange } from "../../core/refs/types.ts";
import type { WorkbookModel } from "../../core/sml/index.ts";

/** Formulas named one by one; past this many the rest are counted. */
const NAMED = 3;

/**
 * "row 9 is in no total: C2 totals C5:C8, which ends right above it; to count it, make that C5:C9", for a rows
 * insert, the batch's one line change, whose new rows no total takes in; null for any other.
 */
export function noTotalFact(after: WorkbookModel, c: HolderChange, only: boolean): string | null {
  if (!only || c.axis !== "row" || c.delta <= 0 || c.grow !== null || c.at < 2) return null;
  const [first, last] = [c.at, c.at + c.delta - 1];
  const home = after.sheets.find((s) => s.key === c.sheet);
  if (home === undefined) return null;
  const it = c.delta === 1 ? "it" : "them";
  const said: string[] = [];
  for (const s of after.sheets)
    for (const row of s.cells.rowNumbers())
      for (const cell of s.cells.row(row)) {
        const f = cell.formula;
        if (f == null || cell.role !== "own") continue;
        for (const r of f.refs) {
          if (r.kind !== "range" || (r.sheet ?? s.key) !== c.sheet) continue;
          const a = r.range;
          // A formula in the rows it reads, a running sum or a new row's own, totals no block above them.
          const inside = s.key === c.sheet && row >= a.top && row <= last;
          if (a.bottom !== first - 1 || a.top >= a.bottom || inside) continue;
          const on = s.key === c.sheet ? "" : `${quoteSheet(s.name)}!`;
          const at = `${on}${formatA1({ top: row, left: cell.at.col, bottom: row, right: cell.at.col }, null)}`;
          const grown = formatA1({ ...a, bottom: last }, null);
          said.push(`${at} totals ${formatA1(a, null)}, which ends right above ${it}; to count ${it}, make that ${grown}`);
        }
      }
  if (said.length === 0) return null;
  const rows = c.delta === 1 ? `row ${first} is` : `rows ${first} to ${last} are`;
  const more = said.length > NAMED ? `; and ${said.length - NAMED} more formulas` : "";
  return `${rows} in no total: ${said.slice(0, NAMED).join("; ")}${more}`;
}
