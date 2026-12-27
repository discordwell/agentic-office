// New rows of a list that a script wrote far under it: openpyxl's `append` goes under the last row that holds anything, a
// line round an empty cell too, so that a list set up for more rows gets the next one below all of these, and one with a
// note under it below the note. Of a sheet whose lists stand under each other with empty rows between nothing is said.
import { cut, rowsNow, sheetsNow, standAside, type Finding } from "@agentic-office/service/ao/check";
import { isFilled, regionsOf } from "@agentic-office/service/core/regions";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { rowsListed } from "./book-places.ts";
import { isLike, LIKE, UNDER_TOTAL } from "./book-put-rows.ts";
import { isRead, readsList } from "./book-under-total.ts";
import type { BookLook } from "./parts.ts";

/** Empty rows without a look of their own from which on they were not left for a reason. */
const EMPTY = 3;

interface Far {
  readonly first: number;
  readonly last: number;
  /** The list's own last row, and its total's under it. */
  readonly end: number;
  readonly total: number | null;
  /** The words of a line between, such as a note under the list. */
  readonly note: string | null;
}

function farOn(was: WorkbookModel, old: SheetModel, sheet: SheetModel): Far[] {
  const { now, sorted } = rowsNow(old, sheet);
  const put = new Map([...now, ...[...sorted].map(([row, from]) => [from, row] as const)]);
  const stood = new Set(put.values());
  const rows = sheet.cells.rowNumbers();
  if (sheet.kind !== "worksheet" || rows.every((r) => stood.has(r))) return [];
  const [list, ...more] = regionsOf(old, was);
  if (list === undefined || more.length > 0 || list.source === "form") return [];
  const own = Array.from({ length: list.data.last - list.data.first + 1 }, (_, k) => list.data.first + k).flatMap((row) => put.get(row) ?? []);
  const [end, top] = [own.at(-1), own[0]];
  if (end === undefined || top === undefined || own.length < LIKE || end - top !== own.length - 1) return [];
  const cols = [list.range.left, list.range.right] as const;
  const filled = (row: number): number => sheet.cells.row(row).filter(isFilled).length;
  const total = list.totalRow === null ? null : (put.get(list.totalRow) ?? null);
  const like = own.slice(-LIKE);
  const least = Math.min(UNDER_TOTAL, cols[1] - cols[0] + 1);
  const start = Math.max(end, total ?? 0) + 1;
  const isNew = (row: number): boolean => !stood.has(row) && filled(row) > 0;
  const first = rows.find((r) => r >= start && filled(r) > 1);
  if (first === undefined || first === start || !isNew(first) || !isLike(sheet, first, like, cols, least)) return [];
  const between = Array.from({ length: first - start }, (_, k) => start + k);
  // A line put in with them is the heading of a list of their own.
  if (between.some(isNew)) return [];
  const [aside] = between.flatMap((r) => sheet.cells.row(r).filter(isFilled));
  const isSetUp = between.every((r) => sheet.cells.row(r).length > 0);
  if (aside === undefined && !isSetUp && between.length < EMPTY) return [];
  let last = first;
  while (isNew(last + 1) && isLike(sheet, last + 1, like, cols, least)) last++;
  if (standAside(sheet, Array.from({ length: last - first + 1 }, (_, k) => first + k), own)) return [];
  return isNew(last + 1) ? [] : [{ first, last, end, total, note: aside === undefined || aside.input.kind !== "text" ? null : aside.input.s.trim() }];
}

export function farRows({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  return [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) =>
    farOn(was.model, old, sheet).flatMap(({ first, last, end, total, note }): Finding[] => {
      const rows = { sheet, first, last };
      if (isRead(now.model, rows) || readsList(rows)) return [];
      const one = first === last;
      const empty = first - Math.max(end, total ?? 0) - 1;
      return [
        {
          key: `far rows ${sheet.name} ${first}`,
          at: `sheet "${sheet.name}", ${rowsListed(Array.from({ length: last - first + 1 }, (_, k) => first + k))}`,
          seen: `new and like the rows of the list that ends in row ${end}, with ${note === null ? `${empty} empty row${empty === 1 ? "" : "s"}` : `"${cut(note)}"`} between them`,
          fix: total === null ? `Put ${one ? "it" : "them"} right under the list, from row ${end + 1} on` : `Put ${one ? "it" : "them"} into the list, above its total in row ${total}, and have that count ${one ? "it" : "them"}`,
          rank: 1,
        },
      ];
    }),
  );
}
