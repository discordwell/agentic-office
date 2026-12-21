// The Word lists a PDF's items make. An item right of the last one is a level under it; one at the place of an earlier
// level, by where its marker or its words start, goes back to it. Items that count on, at one place and in one form,
// are one list even where paragraphs stand between, so an item put among them numbers those after it; a number that
// starts again, or another form, is a list of its own, unless it stands under an item of a level above, where Word
// starts a level again by itself. Paragraphs that are no items end the levels but for one that counts on.
import type { Marker, Value } from "./markers.ts";
import type { Unit } from "./read.ts";
import type { LevelMark, ListLevel, WordList } from "./types.ts";

export interface Listed {
  readonly lists: readonly WordList[];
  /** Each item unit's list and level. */
  readonly of: ReadonlyMap<Unit, { readonly list: number; readonly level: number }>;
}

/** A level as its items so far leave it. */
interface Open {
  readonly x0: number;
  readonly at: number;
  readonly key: string;
  readonly list: number;
  /** Its last item's number; null for bullets. */
  readonly last: Value | null;
}

interface Building {
  readonly mark: LevelMark;
  readonly markers: Marker[];
  readonly loose: boolean[];
}

const NEAR = 3.5;
/** Word's lists have nine levels. */
const DEEPEST = 8;

const formOf = (m: Marker): string => (m.mark.k === "bullet" ? m.mark.sign : `${m.mark.before}#${m.mark.after}`);

/** How far a marker stands from a level's place, by its start or its words' start; Infinity where neither is near. */
function off(o: Open, m: Marker): number {
  const [x, at] = [Math.abs(o.x0 - m.x0), Math.abs(o.at - m.at)];
  return Math.min(x, at) <= NEAR ? Math.min(x, NEAR * 4) + Math.min(at, NEAR * 4) : Infinity;
}

/** What a marker's number is after `last`: the value that counts on, else 1 where it may be, else its first. */
function valueOf(m: Marker, last: Value | null, next: Marker | undefined): Value | null {
  if (m.mark.k === "bullet") return null;
  const { values } = m.mark;
  const on = last === null ? undefined : values.find((v) => v.style === last.style && v.value === last.value + 1);
  if (on !== undefined) return on;
  const after = next?.mark.k === "number" ? next.mark.values : [];
  const leads = values.find((v) => after.some((n) => n.style === v.style && n.value === v.value + 1));
  return leads ?? values.find((v) => v.value === 1) ?? values.at(-1) ?? null;
}

const countsOn = (o: Open, m: Marker): boolean =>
  o.key === formOf(m) &&
  (m.mark.k === "bullet" || (o.last !== null && m.mark.values.some((v) => v.style === o.last?.style && v.value === (o.last?.value ?? 0) + 1)));

/** The level a marker stands at, among those open; past the last for a new one under it. */
function levelOf(open: readonly Open[], m: Marker, parted: boolean): number {
  const at = open.map((o, k) => ({ k, d: off(o, m) })).filter((x) => x.d < Infinity);
  const best = at.sort((a, b) => a.d - b.d || b.k - a.k)[0]?.k;
  if (parted) return best !== undefined && countsOn(open[best] as Open, m) ? best : 0;
  if (best !== undefined) return best;
  return Math.min(DEEPEST, open.findLastIndex((o) => o.x0 < m.x0) + 1);
}

/** The file's lists, and each item's place in them. `units`: all of the file's, in reading order. */
export function listsOf(units: readonly Unit[]): Listed {
  const lists: Map<number, Building>[] = [];
  const of = new Map<Unit, { list: number; level: number }>();
  let open: Open[] = [];
  let parted = false;
  const items = units.filter((u) => u.k === "item");
  for (const u of units) {
    if (u.k !== "item" || u.marker === null) {
      parted ||= u.under === null;
      continue;
    }
    const m = u.marker;
    const level = levelOf(open, m, parted);
    if (parted && !(open[level] !== undefined && off(open[level], m) < Infinity && countsOn(open[level], m))) open = [];
    parted = false;
    const here = open[level];
    const next = items[items.indexOf(u) + 1]?.marker ?? undefined;
    const value = valueOf(m, here?.last ?? null, next);
    const key = formOf(m);
    const on = here !== undefined && countsOn(here, m);
    let list = here?.list ?? -1;
    if (!on) {
      // Under an item of a level above, its list's own next level, where that is free or marks its items so.
      const above = open[level - 1];
      const had = above === undefined ? undefined : lists[above.list]?.get(level);
      const start = value?.value ?? 1;
      const mark: LevelMark =
        m.mark.k === "bullet"
          ? { k: "bullet", sign: m.mark.sign }
          : { k: "number", style: value?.style ?? "decimal", before: m.mark.before, after: m.mark.after, start };
      const alike = had !== undefined && JSON.stringify(had.mark) === JSON.stringify(mark) && here === undefined;
      list = above !== undefined && (had === undefined || alike) ? above.list : lists.push(new Map()) - 1;
      if (lists[list]?.get(level) === undefined) lists[list]?.set(level, { mark, markers: [], loose: [] });
    }
    lists[list]?.get(level)?.markers.push(m);
    const second = u.lines[1];
    if (second !== undefined) lists[list]?.get(level)?.loose.push(Math.abs(second.rect.x0 - m.at) > Math.abs(second.rect.x0 - m.x0));
    of.set(u, { list, level });
    open = [...open.slice(0, level), { x0: m.x0, at: m.at, key, list, last: value }];
  }
  return { lists: lists.map((l) => new Map([...l].map(([k, b]) => [k, levelMade(b)] as const))), of };
}

/** A level as its items stand: its markers' start, or their end where that is the one place they share. */
function levelMade(b: Building): ListLevel {
  const [starts, ends] = [b.markers.map((m) => m.x0), b.markers.map((m) => m.x1)];
  const spread = (xs: readonly number[]): number => Math.max(...xs) - Math.min(...xs);
  const flush = b.mark.k === "number" && spread(starts) > 2 && spread(ends) < 1;
  return {
    mark: b.mark,
    x0: Math.min(...starts),
    at: Math.min(...b.markers.map((m) => m.at)),
    flush: flush ? Math.max(...ends) : null,
    loose: b.loose.filter(Boolean).length * 2 > b.loose.length,
  };
}
