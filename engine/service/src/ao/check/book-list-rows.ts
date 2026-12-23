// The last row of a list that a sheet's filter stands on, after a change wrote rows on under it or took some out: for the
// range that ao check names. A row is of the list where it fills the columns that the list's rows fill, with figures where
// they hold figures; a total ends it.
import type { Area } from "@agentic-office/types";
import { isFilled } from "../../core/regions/index.ts";
import type { CellModel, SheetModel } from "../../core/sml/index.ts";
import type { RowMap } from "./book-rows.ts";

const TOTAL = /^(?:grand\s+|sub-?\s?)?totals?\b|^sum\b|^average\b/iu;
/** Columns that a row has to share with the list, and the part of the list's own columns that they are at least. */
const SHARED = 2;
const PART = 0.75;

type Holds = "figure" | "words" | "either" | null;
/** What a cell holds; "either" for a formula that no program has worked out yet. */
function holdsIn(c: CellModel | undefined): Holds {
  if (!isFilled(c)) return null;
  if (c.formula !== null || c.input.kind === "formula") return c.cached === null ? "either" : c.cached.kind === "number" ? "figure" : "words";
  return c.input.kind === "number" ? "figure" : "words";
}

/** Whether a formula takes cells over its own in one range, as a total does. */
const addsUp = (c: CellModel): boolean =>
  c.formula?.refs.some((r) => r.kind === "range" && r.sheet === null && r.range.top < r.range.bottom && r.range.bottom < c.at.row && r.range.left <= c.at.col && r.range.right >= c.at.col) === true;

export function isTotal(s: SheetModel, row: number): boolean {
  const cells = s.cells.row(row).filter(isFilled);
  const [first] = cells;
  return cells.some(addsUp) || (first?.input.kind === "text" && TOTAL.test(first.input.s.trim()));
}

const isAnyIn = (s: SheetModel, row: number, { left, right }: Area): boolean => s.cells.row(row).some((c) => c.at.col >= left && c.at.col <= right && isFilled(c));

/** What each column of the list holds in at least half of its rows; the others are left out. */
function usualIn(s: SheetModel, at: Area): Map<number, Holds> {
  const rows = s.cells.rowNumbers().filter((r) => r > at.top && r <= at.bottom);
  const out = new Map<number, Holds>();
  for (let col = at.left; col <= at.right; col++) {
    const all = rows.map((r) => holdsIn(s.cells.get(r, col)));
    const usual = (["figure", "words", "either"] as const).find((h) => all.filter((x) => x === h).length * 2 >= rows.length);
    if (usual !== undefined) out.set(col, usual);
  }
  return out;
}

function isLike(s: SheetModel, row: number, usual: ReadonlyMap<number, Holds>): boolean {
  const own = [...usual].map(([col, holds]) => [holds, holdsIn(s.cells.get(row, col))] as const).filter(([, is]) => is !== null);
  const same = own.filter(([was, is]) => was === is || was === "either" || is === "either").length;
  return same >= SHARED && same === own.length && same >= usual.size * PART;
}

/**
 * The row that the list ends at whose filter stood on `had` in the old sheet and has its cells `at` now; null where
 * nothing tells whether the row under it is of the list. `isSet`: the change gave the filter those cells itself.
 */
export function listEnd(rows: RowMap["now"], s: SheetModel, had: Area, to: SheetModel, at: Area, isSet: boolean): number | null {
  const old = new Map([...rows].map(([was, is]) => [is, was]));
  const stoodUnder = (row: number): boolean => {
    const was = old.get(row) ?? 0;
    return was > had.bottom && isAnyIn(s, was, had);
  };
  // Rows taken out of the list pull what stood under it into the filter's cells.
  const pulled = isSet ? undefined : to.cells.rowNumbers().find((r) => r > at.top && r <= at.bottom && stoodUnder(r));
  if (pulled !== undefined) return to.cells.rowNumbers().findLast((r) => r < pulled && isAnyIn(to, r, at)) ?? at.top;
  const inner = Math.floor((at.top + 1 + at.bottom) / 2);
  const isEnd = (row: number): boolean => !isAnyIn(to, row, at) || (isTotal(to, row) && !isTotal(to, inner));
  if (isEnd(at.bottom)) return at.bottom;
  const usual = usualIn(to, at);
  for (let row = at.bottom; ; row++) {
    const next = row + 1;
    if (isEnd(next)) return row;
    const was = old.get(next) ?? 0;
    if (was >= had.top && was <= had.bottom && !isSet) continue;
    const isOfList = isLike(to, next, usual);
    if (stoodUnder(next)) return isOfList ? null : row;
    if (!isOfList || (was >= had.top && was <= had.bottom)) return null;
  }
}
