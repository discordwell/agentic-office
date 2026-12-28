// The states a sheet was in before a write, the last first, for as long as something else holds them: what was found out
// of one may hold for the next.
import type { SheetModel } from "./model.ts";
import { rowsApart } from "./store.ts";

/** So many states back: a save goes through some five before its file is there. */
const STATES = 8;
const BEFORE = new WeakMap<SheetModel, readonly WeakRef<SheetModel>[]>();

export function comesAfter(now: SheetModel, was: SheetModel): void {
  BEFORE.set(now, [new WeakRef(was), ...(BEFORE.get(was) ?? [])].slice(0, STATES));
}

export const earlierSheets = (s: SheetModel): SheetModel[] => (BEFORE.get(s) ?? []).flatMap((r) => r.deref() ?? []);

/** The rows with a height, a look or an outline of their own, or hidden, in pieces that only one of two states has. */
export function rowPropsApart(was: SheetModel, now: SheetModel): readonly number[] {
  if (was.rows === now.rows) return [];
  const [a, b] = [new Set(was.cells.parts), new Set(now.cells.parts)];
  const own = [...was.cells.parts.filter((p) => !b.has(p)), ...now.cells.parts.filter((p) => !a.has(p))];
  if (own.some((p) => p.columns === undefined)) return [...new Set([...was.rows.keys(), ...now.rows.keys()])];
  return [...new Set(own.flatMap((p) => p.columns?.props.map(([row]) => row) ?? []))];
}

/** The rows that hold a cell in a piece only one of two states has. */
export const cellRowsApart = (was: SheetModel, now: SheetModel): readonly number[] => {
  const apart = rowsApart(was.cells, now.cells);
  return [...new Set([...apart.was, ...apart.now])].sort((a, b) => a - b);
};
