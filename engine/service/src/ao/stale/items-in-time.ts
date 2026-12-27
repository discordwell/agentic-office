// The items of a list that each name one day and went by their days, "Vote on 4 May", "Order the timber by 20 May", and
// one whose day was changed, or that is new, which stands before an earlier or after a later one now.
import { datesIn } from "./dates.ts";
import type { Place } from "./places.ts";

/** Items from which on it is no chance that their days rise. */
const LEAST = 3;
/** Changed items past which the list is another one. */
const MOST = 2;

export interface OutOfTime {
  readonly place: Place;
  /** The day it names, and the item beside it that it has passed. */
  readonly shows: string;
  readonly beside: string;
  readonly isLate: boolean;
}

/** An item's one day as a number that grows with it, and whether it names the year; null for any other item. */
function dayOf(p: Place): { readonly n: number; readonly hasYear: boolean; readonly text: string } | null {
  const [date, ...more] = datesIn(p.text);
  const [day, ...ways] = date?.days ?? [];
  return date === undefined || more.length > 0 || day === undefined || ways.length > 0 || day.d === null ? null : { n: (day.y ?? 0) * 10_000 + day.m * 100 + day.d, hasYear: day.y !== null, text: date.text };
}

/** Each list's items, the deeper ones left out. */
function listsIn(places: readonly Place[]): Place[][] {
  const out: Place[][] = [];
  let open: Place[] = [];
  for (const p of places) {
    const [first] = open;
    if (p.item === undefined || first === undefined || p.list !== first.list || p.item < (first.item ?? 0)) {
      open = [];
      if (p.item === undefined) continue;
      out.push(open);
    }
    if (open.length === 0 || p.item === open[0]?.item) open.push(p);
  }
  return out;
}
const isRising = (ns: readonly number[]): boolean => ns.every((n, k) => k === 0 || (ns[k - 1] ?? 0) <= n);

export function outOfTimeIn(before: readonly Place[], after: readonly Place[]): OutOfTime[] {
  const lists = listsIn(after);
  return listsIn(before).flatMap((was): OutOfTime[] => {
    const olds = was.map(dayOf);
    const days = olds.flatMap((d) => d ?? []);
    if (was.length < LEAST || days.length < was.length || new Set(days.map((d) => d.hasYear)).size > 1 || new Set(days.map((d) => d.n)).size < days.length || !isRising(days.map((d) => d.n))) return [];
    const texts = new Set(was.map((p) => p.text));
    const now = lists.find((l) => l.filter((p) => texts.has(p.text)).length >= Math.max(LEAST - 1, was.length - MOST));
    if (now === undefined) return [];
    const items = now.flatMap((place) => {
      const day = dayOf(place);
      return day === null || day.hasYear !== days[0]?.hasYear ? [] : [{ place, day, isFresh: !texts.has(place.text) }];
    });
    const fresh = items.filter((i) => i.isFresh);
    if (fresh.length === 0 || fresh.length > MOST || !isRising(items.filter((i) => !i.isFresh).map((i) => i.day.n))) return [];
    return items.flatMap(({ place, day, isFresh }, k): OutOfTime[] => {
      if (!isFresh) return [];
      const above = items.slice(0, k).findLast((i) => !i.isFresh);
      const below = items.slice(k + 1).find((i) => !i.isFresh);
      const passed = above !== undefined && above.day.n > day.n ? above : below !== undefined && below.day.n < day.n ? below : undefined;
      return passed === undefined ? [] : [{ place, shows: day.text, beside: passed.day.text, isLate: passed === below }];
    });
  });
}
