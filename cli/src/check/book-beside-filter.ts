// Columns put beside a list that its filter, or its table, does not take in, as a script leaves them that writes a
// heading and its values into the next empty columns. Whoever then sorts by the filter's arrows moves the columns it
// covers and no other, so each typed value comes to stand in another record's row. Formulas follow the row they stand in,
// where each row has one. A sheet's own filter that was there before the change is spoken of with the sheet's settings.
import { cut, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import type { SheetModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1, type Area } from "@agentic-office/types";
import { listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Fewer rows than this are no list that somebody sorts. */
const ROWS = 3;
/** The least share of a list's rows that a column beside it has a typed value in, to be one of the list's. */
const HELD = 0.5;

interface Filtered {
  /** The table's name; null for the sheet's own filter. */
  readonly table: string | null;
  readonly range: Area;
}
const filteredIn = (s: SheetModel): Filtered[] => [
  ...(s.autoFilter === null ? [] : [{ table: null, range: s.autoFilter }]),
  ...s.tables.filter((t) => t.query === null).map((t) => ({ table: t.name, range: { ...t.range, bottom: t.range.bottom - (t.totals ? 1 : 0) } })),
];

interface Beside {
  readonly right: number;
  /** The headings of the columns that a sort would part from their rows. */
  readonly heads: readonly string[];
}
/** The columns with a heading right beside a filtered list, where one of them holds typed values down the list, or formulas in some of its rows. */
function besideOf(s: SheetModel, { top, bottom, right }: Area): Beside | null {
  if (bottom - top < ROWS) return null;
  const heads: string[] = [];
  let last = right;
  for (let col = right + 1; ; col++) {
    const head = s.cells.get(top, col)?.input;
    if (head?.kind !== "text" || head.s.trim() === "" || s.cols.get(col)?.hidden === true) break;
    let [typed, reckoned] = [0, 0];
    for (let row = top + 1; row <= bottom; row++) {
      const c = s.cells.get(row, col);
      if (c?.formula != null) reckoned++;
      else if (c !== undefined && c.input.kind !== "empty" && !(c.input.kind === "text" && c.input.s.trim() === "")) typed++;
    }
    if (typed >= (bottom - top) * HELD || (reckoned >= ROWS && reckoned + typed < bottom - top)) {
      heads.push(head.s.replace(/\s+/gu, " ").trim());
      last = col;
    }
  }
  return heads.length === 0 ? null : { right: last, heads };
}

export function besideFilter({ was, now }: BookLook): Finding[] {
  const from = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([a, b]) => [b, a] as const));
  return now.model.sheets.flatMap((sheet) => {
    const old = from.get(sheet);
    const had = old === undefined ? [] : filteredIn(old).filter((f) => besideOf(old, f.range) !== null);
    return filteredIn(sheet).flatMap(({ table, range }): Finding[] => {
      const beside = besideOf(sheet, range);
      if (beside === null || (table === null && old?.autoFilter != null) || had.some((f) => f.table === table)) return [];
      const { right, heads } = beside;
      const [one, on] = [heads.length === 1, formatA1({ ...range, right }, null)];
      const what = table === null ? "the filter" : `the table "${table}"`;
      return [{
        key: `beside filter ${sheet.name} ${table ?? ""}`,
        at: `sheet "${sheet.name}", ${formatA1({ ...range, left: range.right + 1, right }, null)}`,
        seen: `${what} ends at column ${columnLetters(range.right)}, before ${listed(heads.map((h) => `"${cut(h, 30)}"`))}: a sort by its arrows moves the columns up to ${columnLetters(range.right)} and leaves ${one ? "that one" : "those"} where ${one ? "it is" : "they are"}, beside other rows`,
        fix: table === null ? `Set the filter on ${on} (openpyxl: sheet.auto_filter.ref = "${on}")` : `Make the table ${formatA1({ ...range, bottom: sheet.tables.find((t) => t.name === table)?.range.bottom ?? range.bottom, right }, null)}, with a column for each of its headings`,
        rank: 2,
      }];
    });
  });
}
