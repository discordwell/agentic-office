// A table as its rows stood before a save and as they stand after it, for what its columns kept.
import type { Place } from "./places.ts";

export interface Table {
  readonly heads: readonly string[];
  readonly body: readonly Place[];
}
export const cellOf = (p: Place, k: number): string => (p.cells?.[k] ?? "").trim();
export const underSaid = (t: Table, k: number): string => (t.heads[k] === undefined || t.heads[k] === "" ? "in this column" : `under "${t.heads[k]}"`);
/** The rows whose cell in a column is another than it was, new rows included. */
export const newOf = (was: Table, now: Table, k: number): ReadonlySet<Place> => {
  const had = new Map(was.body.map((p) => [p.id, cellOf(p, k)]));
  return new Set(now.body.filter((p) => had.get(p.id) !== cellOf(p, k)));
};
