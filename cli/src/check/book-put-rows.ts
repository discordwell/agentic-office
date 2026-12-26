// The rows a change put into a list of a workbook, right under it, or under the list's total: for the finders that ask whether
// such rows look and count as the list's own do. A row is taken for one of the list where most of its cells hold what
// the list's last rows hold in the same columns, so that a total, a note or a heading under a list is none.
import { isTotal, rowsNow, sheetsNow } from "@agentic-office/service/ao/check";
import { isFilled, regionsOf } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import type { BookLook } from "./parts.ts";

/** Rows of the list by which a new one is judged. */
export const LIKE = 3;
/** Columns that hold the same, of which one at least holds figures; more under a total, where notes and rests stand too. */
const COLUMNS = 2;
export const UNDER_TOTAL = 3;

export interface PutRows {
  readonly sheet: SheetModel;
  readonly first: number;
  readonly last: number;
  /** The rows of the list by them that were there before, the nearest first. */
  readonly like: readonly number[];
  /** All of them. */
  readonly list: readonly number[];
  /** The columns of the list. */
  readonly cols: readonly [left: number, right: number];
  /** Among the list's rows, right under its last one, or under its total. */
  readonly where: "within" | "end" | "under total";
}

type Holds = "figure" | "words" | "nothing";
const holds = (c: CellModel | undefined): Holds => {
  if (c === undefined || !isFilled(c)) return "nothing";
  if (c.formula !== null) return c.cached === null || c.cached.kind === "number" ? "figure" : "words";
  return c.input.kind === "number" ? "figure" : "words";
};

export function isLike(sheet: SheetModel, row: number, like: readonly number[], [left, right]: PutRows["cols"], least: number): boolean {
  let [same, figures, other] = [0, 0, 0];
  for (let col = left; col <= right; col++) {
    const own = holds(sheet.cells.get(row, col));
    const all = new Set(like.map((r) => holds(sheet.cells.get(r, col))));
    const [above] = all;
    if (own === "nothing" || all.size > 1) continue;
    if (own !== above) other++;
    else {
      same++;
      if (own === "figure") figures++;
    }
  }
  return same >= least && figures > 0 && other * 3 <= same && !isTotal(sheet, row);
}

function putOn(was: WorkbookModel, old: SheetModel, sheet: SheetModel): PutRows[] {
  const { now, sorted } = rowsNow(old, sheet);
  const put = new Map([...now, ...[...sorted].map(([row, from]) => [from, row] as const)]);
  const stood = new Set(put.values());
  if (sheet.kind !== "worksheet" || sheet.cells.rowNumbers().every((r) => stood.has(r))) return [];
  return regionsOf(old, was).flatMap((r): PutRows[] => {
    if (r.source === "form") return [];
    const own = Array.from({ length: r.data.last - r.data.first + 1 }, (_, k) => r.data.first + k).flatMap((row) => put.get(row) ?? []).toSorted((a, b) => a - b);
    const cols = [r.range.left, r.range.right] as const;
    if (own.length < LIKE) return [];
    const under = (row: number, like: readonly number[], where: PutRows["where"]): PutRows[] => {
      let last = row;
      while (!stood.has(last + 1) && isLike(sheet, last + 1, like, cols, where === "under total" ? UNDER_TOTAL : COLUMNS)) last++;
      return last === row ? [] : [{ sheet, first: row + 1, last, like, list: own, cols, where }];
    };
    const total = r.totalRow === null ? undefined : put.get(r.totalRow);
    return [
      ...own.flatMap((row, k) => under(row, k + 1 >= LIKE ? own.slice(k + 1 - LIKE, k + 1).toReversed() : own.slice(0, LIKE), k === own.length - 1 ? "end" : "within")),
      ...(total === undefined ? [] : under(total, own.slice(-LIKE).toReversed(), "under total")),
    ];
  });
}

// Several finders ask of one check.
const found = new WeakMap<BookLook, readonly PutRows[]>();

/** The runs of rows a change put into the lists of a workbook; none where no old file is known. */
export function putRows(look: BookLook): readonly PutRows[] {
  const { was, now } = look;
  const rows = found.get(look) ?? (was === null ? [] : [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) => putOn(was.model, old, sheet)));
  found.set(look, rows);
  return rows;
}

export const rowsSaid = ({ first, last }: PutRows): string => (first === last ? `row ${first}` : `rows ${first} to ${last}`);
