// Drop-down lists and input rules that refused a wrong entry and, since a script wrote them anew, take any: openpyxl
// makes a rule that shows its list and stops nothing unless it is told to, and nothing on the sheet says so.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { validationAt } from "@agentic-office/service/core/regions";
import type { SheetModel, Validation } from "@agentic-office/service/core/sml";
import { cellsOn, listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** The first cells of the ranges that a rule of the same type held before and stopped a wrong entry in, and none stops one in now. */
const heldIn = (old: SheetModel, now: SheetModel, v: Validation): { readonly row: number; readonly col: number }[] =>
  v.at.map((r) => ({ row: r.top, col: r.left })).filter(({ row, col }) => {
    const had = validationAt(old, row, col);
    const stops = now.validations.some((o) => o.stops && o.at.some((a) => row >= a.top && row <= a.bottom && col >= a.left && col <= a.right));
    return had?.type === v.type && had.stops && !stops;
  });

export function listsOpen({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  return [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) => {
    const open = sheet.validations.filter((v) => !v.stops && v.type !== "any").map((rule) => ({ rule, cells: heldIn(old, sheet, rule) })).filter(({ cells }) => cells.length > 0);
    if (open.length === 0) return [];
    const [cells, one] = [open.flatMap((o) => o.cells), open.length === 1];
    const kinds = [...new Set(open.map(({ rule }) => (rule.type === "list" ? "drop-down list" : "input rule")))];
    return [{
      ...{ key: `lists open ${sheet.name}`, at: cellsOn(sheet.name, cells), rank: 2 },
      seen: `${one ? `its ${kinds[0] ?? ""} takes` : `their ${listed(kinds.map((k) => `${k}s`))} take`} any entry now, and refused a wrong one before the change`,
      fix: `Unless that was asked for, let ${one ? "it" : "them"} stop a wrong entry again (openpyxl: \`showErrorMessage = True\` on ${one ? "the" : "each"} DataValidation, which it leaves off by itself)`,
    }];
  });
}
