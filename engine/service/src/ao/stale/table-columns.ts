// A table as its rows stood before a save and as they stand after it, for what its columns kept.
import { DAY_NAMES } from "./dates.ts";
import type { Place } from "./places.ts";

export interface Table {
  readonly heads: readonly string[];
  readonly body: readonly Place[];
}
export const cellOf = (p: Place, k: number): string => (p.cells?.[k] ?? "").trim();
export const underSaid = (t: Table, k: number): string => (t.heads[k] === undefined || t.heads[k] === "" ? "in this column" : `under "${t.heads[k]}"`);
/** Whether a table was cut to some of its rows, as to the three largest: two went or more, and a third of them all. Of one that was taken out alone what is said of all has to go along. */
export const isCutDown = (was: number, now: number): boolean => was - now > 1 && 3 * (was - now) >= was;
/** What a heading says its column gives, without its figures and its months: "Hire 2030" and "Hire 2031" give one thing, "Hire" and "Hire a day" two. */
export const thingOf = (head: string | undefined): string => (head?.toLowerCase().match(/\p{L}+/gu) ?? []).filter((w) => !DAY_NAMES.has(w)).join(" ");
/** Whether a row's cell, or a chart's value, is of another thing than it was, by its column's heading or its series' name. */
export function turnedIn(before: readonly Place[], after: readonly Place[]): (was: Place, is: Place, k: number) => boolean {
  const headOf = (places: readonly Place[]): ((p: Place, k: number) => string | undefined) => {
    const heads = new Map<string, Place>();
    for (const p of places) if (p.cells !== undefined && p.table !== undefined && p.drawn === undefined && !heads.has(p.table)) heads.set(p.table, p);
    return (p, k) => (p.drawn === undefined ? heads.get(p.table ?? "")?.cells?.[k] : p.cells?.[0]);
  };
  const [had, has] = [headOf(before), headOf(after)];
  return (was, is, k) => thingOf(had(was, k)) !== thingOf(has(is, k));
}
/** The rows whose cell in a column is another than it was, new rows included. */
export const newOf = (was: Table, now: Table, k: number): ReadonlySet<Place> => {
  const had = new Map(was.body.map((p) => [p.id, cellOf(p, k)]));
  return new Set(now.body.filter((p) => had.get(p.id) !== cellOf(p, k)));
};
