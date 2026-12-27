// Rows put into a list that nobody sees: written into rows that were hidden, under the list or among its own, or copied
// from a hidden one. The totals count them, and who looks for the new entry does not find it. A filter hides rows too,
// and what it is set to show is held against them elsewhere (book-filter-behind.ts); so do the lines of a folded group.
import type { Finding } from "@agentic-office/service/ao/check";
import type { SheetModel } from "@agentic-office/service/core/sml";
import { rowsListed } from "./book-places.ts";
import { putRows, type PutRows } from "./book-put-rows.ts";
import type { BookLook } from "./parts.ts";

const isHidden = (sheet: SheetModel, row: number): boolean => sheet.rows.get(row)?.hidden === true;
/** Whether the list has a filter that hides rows of it. */
const isFiltered = ({ sheet, first, list }: PutRows): boolean =>
  list.some((r) => isHidden(sheet, r)) && [sheet.autoFilter, ...sheet.tables.map((t) => t.range)].some((a) => a !== null && a.top < first && list.some((r) => r >= a.top && r <= a.bottom));

export function newHidden(look: BookLook): Finding[] {
  return putRows(look).flatMap((rows): Finding[] => {
    const { sheet, first, last, like } = rows;
    const hidden = Array.from({ length: last - first + 1 }, (_, k) => first + k).filter((r) => isHidden(sheet, r));
    if (hidden.length === 0 || like.some((r) => isHidden(sheet, r)) || isFiltered(rows)) return [];
    const one = hidden.length === 1;
    return [{
      key: `new hidden ${sheet.name} ${first}`,
      at: `sheet "${sheet.name}", ${rowsListed(hidden)}`,
      seen: `new in the list and hidden: nobody who opens the sheet sees ${one ? "it" : "them"}`,
      fix: `Show ${one ? "it" : "them"} (openpyxl: sheet.row_dimensions[${one ? hidden[0] : "row"}].hidden = False)`,
      rank: 1,
    }];
  });
}
