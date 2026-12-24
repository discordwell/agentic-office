// The places of one reading of a file under the names those of an earlier reading have, for a file that another program
// changed: each reading draws its lines' anchors anew, so a line is known again by its words. A field of a form is
// known by its label. A line that stands once in both is the same line wherever it went; between two such, in order,
// the lines most like each other are, and a line alone between them; last, those that went elsewhere and changed there.
// The rest are new, and those of the old reading gone.
import type { Place } from "./places.ts";

/** Lines between two known ones past which none is looked for: so many rewritten in one run are another text. */
const RUN = 250;
/** How like each other two lines are at the least, by their words in common, from 0 to 1: in their order, and out of it. */
const LIKE = 0.5;
const ELSEWHERE = 0.6;
/** Rows of two labels, unless hardly a word is another. */
const RELABELLED = 0.75;

type Pair = readonly [was: number, now: number];

const keyOf = (p: Place): string => (p.label !== undefined && p.table === undefined ? `field ${p.label}` : `${p.kind} ${p.text}`);

/** The places that stand once in each, by their words or their label. */
function once(before: readonly Place[], after: readonly Place[]): Pair[] {
  const alone = (places: readonly Place[]): Map<string, number> => {
    const at = new Map<string, number>();
    places.forEach((p, k) => at.set(keyOf(p), at.has(keyOf(p)) ? -1 : k));
    return at;
  };
  const now = alone(after);
  return [...alone(before)].flatMap(([key, was]): Pair[] => {
    const to = now.get(key) ?? -1;
    return was < 0 || to < 0 ? [] : [[was, to]];
  });
}

/** The most of the pairs that keep their order on both sides. `pairs`: by the first. */
function inOrder(pairs: readonly Pair[]): Pair[] {
  // The last pair of the best run of each length, and the pair before each.
  const ends: number[] = [];
  const from: number[] = [];
  pairs.forEach(([, now], k) => {
    let [low, high] = [0, ends.length];
    while (low < high) {
      const mid = (low + high) >> 1;
      if ((pairs[ends[mid] ?? 0]?.[1] ?? 0) < now) low = mid + 1;
      else high = mid;
    }
    from.push(low === 0 ? -1 : (ends[low - 1] ?? -1));
    ends[low] = k;
  });
  const out: Pair[] = [];
  for (let k = ends.at(-1) ?? -1; k >= 0; k = from[k] ?? -1) out.push(pairs[k] ?? [0, 0]);
  return out.reverse();
}

const wordsOf = (p: Place): Set<string> => new Set(p.text.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? []);

/** How like each other a place of `a` and one of `b` are, by their indexes: 0 for two things. */
function likeness(a: readonly Place[], b: readonly Place[]): (i: number, j: number) => number {
  const [x, y] = [a.map(wordsOf), b.map(wordsOf)];
  return (i, j) => {
    const [p, q] = [x[i] ?? new Set<string>(), y[j] ?? new Set<string>()];
    if (a[i]?.kind !== b[j]?.kind) return 0;
    if (a[i]?.text === b[j]?.text) return 1;
    if (p.size + q.size === 0) return 0;
    const n = (2 * [...p].filter((w) => q.has(w)).length) / (p.size + q.size);
    return n < RELABELLED && a[i]?.cells?.[0] !== b[j]?.cells?.[0] ? 0 : n;
  };
}

/** The pairs of two runs of places that are most like each other, in their order. */
function likest(a: readonly Place[], b: readonly Place[]): Pair[] {
  const [first, only] = [a[0], b[0]];
  if (first === undefined || only === undefined || a.length > RUN || b.length > RUN) return [];
  if (a.length === 1 && b.length === 1) return first.kind === only.kind ? [[0, 0]] : [];
  const like = likeness(a, b);
  // best[i][j]: how much the places from i and from j on have in common at the most.
  const best = Array.from({ length: a.length + 1 }, () => new Float64Array(b.length + 1));
  const at = (i: number, j: number): number => best[i]?.[j] ?? 0;
  for (let i = a.length - 1; i >= 0; i--)
    for (let j = b.length - 1; j >= 0; j--) {
      const n = like(i, j);
      (best[i] ?? new Float64Array())[j] = Math.max(at(i + 1, j), at(i, j + 1), n < LIKE ? 0 : n + at(i + 1, j + 1));
    }
  const out: Pair[] = [];
  for (let i = 0, j = 0; i < a.length && j < b.length; )
    if (at(i, j) === at(i + 1, j)) i++;
    else if (at(i, j) === at(i, j + 1)) j++;
    else out.push([i++, j++]);
  return out;
}

/** The pairs of the places left over that are most like each other, in any order. */
function elsewhere(a: readonly Place[], b: readonly Place[]): Pair[] {
  if (a.length > RUN || b.length > RUN) return [];
  const like = likeness(a, b);
  const all = a.flatMap((_, i) => b.map((_b, j) => [i, j, like(i, j)] as const)).filter(([, , n]) => n >= ELSEWHERE);
  const [had, has] = [new Set<number>(), new Set<number>()];
  return all
    .sort((p, q) => q[2] - p[2])
    .flatMap(([i, j]): Pair[] => {
      if (had.has(i) || has.has(j)) return [];
      had.add(i);
      has.add(j);
      return [[i, j]];
    });
}

/** The pairs of the slides' own places, by the slides' numbers. */
function slidesOf(before: readonly Place[], after: readonly Place[], slides: ReadonlyMap<number, number>): Pair[] {
  const at = new Map(after.flatMap((p, k) => (p.slide === undefined ? [] : [[p.slide, k] as const])));
  return before.flatMap((p, k): Pair[] => {
    const to = p.slide === undefined ? undefined : at.get(slides.get(p.slide) ?? 0);
    return to === undefined ? [] : [[k, to]];
  });
}

/** Each pair of `before` and `after`, by their indexes. */
function pairsOf(before: readonly Place[], after: readonly Place[], slides: ReadonlyMap<number, number>): Pair[] {
  const given = slidesOf(before, after, slides);
  const [olds, news] = [new Set(given.map(([was]) => was)), new Set(given.map(([, now]) => now))];
  const known = [...given, ...once(before, after).filter(([was, now]) => !olds.has(was) && !news.has(now))].toSorted((a, b) => a[0] - b[0]);
  const [had, has] = [new Set(known.map(([was]) => was)), new Set(known.map(([, now]) => now))];
  const found: Pair[] = [...known];
  /** Pairs those of the two runs that have none, as `by` pairs them. */
  const pair = (from: Pair, to: Pair, by: typeof likest): void => {
    const free = (low: number, high: number, taken: ReadonlySet<number>): number[] =>
      Array.from({ length: Math.max(0, high - low) }, (_, k) => low + k).filter((k) => !taken.has(k));
    const [a, b] = [free(from[0], to[0], had), free(from[1], to[1], has)];
    for (const [p, q] of by(a.flatMap((k) => before[k] ?? []), b.flatMap((k) => after[k] ?? []))) {
      const [was, now] = [a[p] ?? 0, b[q] ?? 0];
      had.add(was);
      has.add(now);
      found.push([was, now]);
    }
  };
  const end: Pair = [before.length, after.length];
  let from: Pair = [0, 0];
  for (const to of [...inOrder(known), end]) {
    pair(from, to, likest);
    from = [to[0] + 1, to[1] + 1];
  }
  pair([0, 0], end, elsewhere);
  return found;
}

/**
 * `after` with the names `before` has for the same places, tables and lists. `slides`: the number a slide
 * had with the one it has now, for those known by more than their titles.
 */
export function pairedPlaces(before: readonly Place[], after: readonly Place[], slides: ReadonlyMap<number, number> = new Map()): Place[] {
  const was = new Map(pairsOf(before, after, slides).map(([p, q]) => [q, before[p]]));
  const names = (of: "table" | "list"): Map<string, string> => {
    const out = new Map<string, string>();
    for (const [k, p] of was) {
      const [old, own] = [p?.[of], after[k]?.[of]];
      if (old !== undefined && own !== undefined && !out.has(own)) out.set(own, old);
    }
    return out;
  };
  const [tables, lists] = [names("table"), names("list")];
  return after.map((p, k) => ({
    ...p,
    id: was.get(k)?.id ?? `new ${p.id}`,
    ...(p.table === undefined ? {} : { table: tables.get(p.table) ?? `new ${p.table}` }),
    ...(p.list === undefined ? {} : { list: lists.get(p.list) ?? `new ${p.list}` }),
  }));
}

/** `after` with the names `before` has for lines that went elsewhere whole, where a save draws the anchor of such a line anew. */
export function movedPlaces(before: readonly Place[], after: readonly Place[]): readonly Place[] {
  const [had, has] = [new Set(before.map((p) => p.id)), new Set(after.map((p) => p.id))];
  const [gone, fresh] = [before.filter((p) => !has.has(p.id)), after.filter((p) => !had.has(p.id))];
  const names = new Map(once(gone, fresh).map(([was, now]) => [fresh[now]?.id, gone[was]?.id]));
  return after.map((p) => ({ ...p, id: names.get(p.id) ?? p.id }));
}
