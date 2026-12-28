// Which line of a newer sheet each filled line of an older one is, by what stands in it and not by its number. Lines that
// hold the same are the same, two alike in their order; of those left, one that kept most of what it held is that line
// changed. Lines may come out in another order, as a sort leaves them.
import { FORMULA, isReworded, type Line } from "./signs.ts";
import { rising } from "./line-map.ts";

/** Places in the two lists, older to newer. */
class Pairs {
  readonly to: Int32Array;
  readonly from: Int32Array;

  constructor(old: number, now: number) {
    this.to = new Int32Array(old).fill(-1);
    this.from = new Int32Array(now).fill(-1);
  }

  add(a: number, b: number): void {
    this.to[a] = b;
    this.from[b] = a;
  }
  isFree(a: number, b: number): boolean {
    return this.to[a] === -1 && this.from[b] === -1;
  }
}

const left = (of: Int32Array): number[] => {
  const out: number[] = [];
  for (let k = 0; k < of.length; k++) if (of[k] === -1) out.push(k);
  return out;
};

/** Each line's signs as one word, those at `past` left out; "" for one with no more than formulas. */
function wordOf(l: Line, past: ReadonlySet<number> | null): string {
  // Joined at the end: grown sign by sign, each of a long sheet's lines would hold every step of it.
  const out: string[] = [];
  let tells = false;
  for (let k = 0; k < l.at.length; k++) {
    const at = l.at[k] ?? 0;
    if (past?.has(at) === true) continue;
    const sign = l.signs[k] ?? "";
    if (sign !== FORMULA) tells = true;
    out.push(String(at), "\u0001", sign, "\u0002");
  }
  return tells || past === null ? out.join("") : "";
}

/** The first and the last lines as far as they hold the same, then each word both have, two alike in their order. */
function alike(p: Pairs, old: readonly number[], now: readonly number[], a: (k: number) => string, b: (k: number) => string): void {
  const places = (of: readonly number[], word: (k: number) => string): Map<string, number[]> => {
    const by = new Map<string, number[]>();
    for (const k of of) {
      const w = word(k);
      if (w === "") continue;
      const list = by.get(w);
      if (list === undefined) by.set(w, [k]);
      else list.push(k);
    }
    return by;
  };
  const [had, has] = [places(old, a), places(now, b)];
  const many: [number[], number[]][] = [];
  for (const [w, from] of had) {
    const to = has.get(w);
    if (to === undefined) continue;
    if (from.length === 1 && to.length === 1) p.add(from[0] ?? 0, to[0] ?? 0);
    else many.push([from, to]);
  }
  if (many.length === 0) return;
  // One of several alike goes with the line over it, or under it, before any is looked for elsewhere.
  for (const step of [1, -1] as const) {
    const repeated = many.flatMap(([from]) => from).sort((x, y) => (x - y) * step);
    for (const k of repeated) {
      const beside = p.to[k - step];
      const to = beside === undefined || beside === -1 ? -1 : beside + step;
      if (to >= 0 && to < p.from.length && p.isFree(k, to) && a(k) === b(to)) p.add(k, to);
    }
  }
  for (const [from, to] of many) {
    const free = to.filter((k) => p.from[k] === -1);
    for (const [k, one] of from.filter((x) => p.to[x] === -1).entries()) {
      const its = free[k];
      if (its !== undefined) p.add(one, its);
    }
  }
}

/** So few lines without their own are looked at one by one. */
const FEW = 8;

/**
 * The places across the lines that tell nothing of which line is which: where most of what stood there does not stand
 * there any more, as in a column that was filled in, and where the lines are only counted, 1, 2, 3.
 */
function untelling(old: readonly Line[], now: readonly Line[], a: readonly number[], b: readonly number[]): Set<number> {
  const bags = (lines: readonly Line[], of: readonly number[]): Map<number, { n: number; counted: number; last: number; signs: Map<string, number> }> => {
    const by = new Map<number, { n: number; counted: number; last: number; signs: Map<string, number> }>();
    for (const k of of) {
      const l = lines[k];
      if (l === undefined) continue;
      for (let i = 0; i < l.at.length; i++) {
        const [at, sign] = [l.at[i] ?? 0, l.signs[i] ?? ""];
        if (sign === FORMULA) continue;
        let bag = by.get(at);
        if (bag === undefined) by.set(at, (bag = { n: 0, counted: 0, last: Number.NaN, signs: new Map() }));
        bag.n++;
        bag.signs.set(sign, (bag.signs.get(sign) ?? 0) + 1);
        const n = sign.startsWith("n") ? Number(sign.slice(1)) : Number.NaN;
        if (n === bag.last + 1) bag.counted++;
        bag.last = n;
      }
    }
    return by;
  };
  const [had, has] = [bags(old, a), bags(now, b)];
  const out = new Set<number>();
  for (const at of new Set([...had.keys(), ...has.keys()])) {
    const [x, y] = [had.get(at), has.get(at)];
    let both = 0;
    if (x !== undefined && y !== undefined) for (const [sign, n] of x.signs) both += Math.min(n, y.signs.get(sign) ?? 0);
    const counts = (z: typeof x): boolean => z !== undefined && z.n > 2 && z.counted >= (z.n - 1) * 0.9;
    if (both < Math.max(x?.n ?? 0, y?.n ?? 0) * 0.5 || (counts(x) && counts(y))) out.add(at);
  }
  return out;
}

/** What a sign at a place is worth for telling a line by it: the more lines have it there, the less. */
function worths(lists: readonly (readonly Line[])[]): (at: number, sign: string) => number {
  const columns = new Map<number, Map<string, number>>();
  const of = (at: number): Map<string, number> => {
    let by = columns.get(at);
    if (by !== undefined) return by;
    by = new Map();
    for (const lines of lists)
      for (const l of lines) {
        // Most lines have a cell at each place, so it stands at its own number or close before.
        const k = l.at[at - (l.at[0] ?? 0)] === at ? at - (l.at[0] ?? 0) : l.at.indexOf(at);
        if (k >= 0) by.set(l.signs[k] ?? "", (by.get(l.signs[k] ?? "") ?? 0) + 1);
      }
    columns.set(at, by);
    return by;
  };
  return (at, sign) => (sign === FORMULA ? 0.05 : 1 / (1 + Math.log2(Math.max(1, (of(at).get(sign) ?? 1) / lists.length))));
}

/** How much of what the fuller of two lines holds stands in both, from 0 to 1. */
export function likeness(a: Line, b: Line, worth: (at: number, sign: string) => number): number {
  let [both, x, y, j] = [0, 0, 0, 0];
  for (let i = 0; i < a.at.length; i++) {
    const [at, sign] = [a.at[i] ?? 0, a.signs[i] ?? ""];
    const w = worth(at, sign);
    x += w;
    while (j < b.at.length && (b.at[j] ?? 0) < at) {
      y += worth(b.at[j] ?? 0, b.signs[j] ?? "");
      j++;
    }
    if (j < b.at.length && b.at[j] === at) {
      if (b.signs[j] === sign) both += w;
      y += worth(at, b.signs[j] ?? "");
      j++;
    }
  }
  for (; j < b.at.length; j++) y += worth(b.at[j] ?? 0, b.signs[j] ?? "");
  return Math.max(x, y) === 0 ? 0 : both / Math.max(x, y);
}

/** From which share of what it held a line is the same one, changed. */
const CHANGED = 0.5;
/**
 * Whether both lines begin with the same words, which no other line has there: a name, by which a reader knows the row. Or
 * with a name that got words, or lost some, where something else of the row stands as it stood.
 */
function isNamesake(a: Line, b: Line, worth: (at: number, sign: string) => number): boolean {
  const k = a.signs.findIndex((s) => s.startsWith("t"));
  const [at, sign] = [a.at[k] ?? 0, a.signs[k] ?? ""];
  const its = k < 0 ? undefined : b.signs[b.at.indexOf(at)];
  if (its === undefined || b.signs.find((s) => s.startsWith("t")) !== its || worth(at, sign) !== 1) return false;
  return its === sign || (worth(at, its) === 1 && isReworded(sign, its) && a.at.some((c, i) => c !== at && a.signs[i] !== FORMULA && b.signs[b.at.indexOf(c)] === a.signs[i] && worth(c, a.signs[i] ?? "") === 1));
}
/** How much its name counts for which of two lines a line is, one of the name or one that holds the rest of it. */
const NAME = 0.15;
const likenessOf = (a: Line, b: Line, worth: (at: number, sign: string) => number): number => {
  const like = likeness(a, b, worth);
  return isNamesake(a, b, worth) ? Math.max(like, CHANGED) + NAME : like;
};
/** The most cells looked at to hold every line between two known ones against every other. */
const CELLS_LOOKED_AT = 1_000_000;

/** The lines between two that are known: those most alike, in their order. */
function between(p: Pairs, old: readonly Line[], now: readonly Line[], a: readonly number[], b: readonly number[], worth: (at: number, sign: string) => number): void {
  const [n, m] = [a.length, b.length];
  const like = new Float32Array(n * m);
  const best = new Float32Array((n + 1) * (m + 1));
  const w = m + 1;
  for (let i = 1; i <= n; i++)
    for (let j = 1; j <= m; j++) {
      const [x, y] = [old[a[i - 1] ?? 0], now[b[j - 1] ?? 0]];
      const s = x === undefined || y === undefined ? 0 : likenessOf(x, y, worth);
      like[(i - 1) * m + j - 1] = s;
      const pair = s >= CHANGED ? (best[(i - 1) * w + j - 1] ?? 0) + s : 0;
      best[i * w + j] = Math.max(best[(i - 1) * w + j] ?? 0, best[i * w + j - 1] ?? 0, pair);
    }
  for (let [i, j] = [n, m]; i > 0 && j > 0; ) {
    const s = like[(i - 1) * m + j - 1] ?? 0;
    if (s >= CHANGED && best[i * w + j] === Math.fround((best[(i - 1) * w + j - 1] ?? 0) + s)) p.add(a[--i] ?? 0, b[--j] ?? 0);
    else if (best[i * w + j] === best[(i - 1) * w + j]) i--;
    else j--;
  }
}

/** How often the lines left are gone through: one that two were most like leaves the other its next best. */
const PASSES = 3;
/** A sign that stands in more lines than this at its place is not what a line is looked for by. */
const COMMON = 20;

/** Lines left anywhere, by the signs few others have: each with the one most like it, where that has none more like. */
function anywhere(p: Pairs, old: readonly Line[], now: readonly Line[], worth: (at: number, sign: string) => number): boolean {
  const [a, b] = [left(p.to), left(p.from)];
  if (a.length === 0 || b.length === 0) return false;
  const by = new Map<string, number[]>();
  for (const k of b) {
    const l = now[k];
    if (l === undefined) continue;
    for (let i = 0; i < l.at.length; i++) {
      if (l.signs[i] === FORMULA) continue;
      const key = `${l.at[i]}\u0001${l.signs[i]}`;
      const list = by.get(key);
      if (list === undefined) by.set(key, [k]);
      else if (list.length <= COMMON) list.push(k);
    }
  }
  const bestOf = new Map<number, { a: number; s: number }>();
  for (const k of a) {
    const l = old[k];
    if (l === undefined) continue;
    const seen = new Set<number>();
    for (let i = 0; i < l.at.length; i++) {
      const list = by.get(`${l.at[i]}\u0001${l.signs[i]}`);
      if (list !== undefined && list.length <= COMMON) for (const x of list) seen.add(x);
    }
    let best = { b: -1, s: 0 };
    for (const x of seen) {
      const y = now[x];
      // Of two as much alike, the one in the same place.
      const s = y === undefined ? 0 : likenessOf(l, y, worth) + (y.n === l.n ? 0.001 : 0);
      if (s > best.s) best = { b: x, s };
    }
    if (best.s < CHANGED) continue;
    const had = bestOf.get(best.b);
    if (had === undefined || had.s < best.s) bestOf.set(best.b, { a: k, s: best.s });
  }
  for (const [to, { a: k }] of bestOf) p.add(k, to);
  return bestOf.size > 0;
}

/** Calls `each` with the free lines between every two neighbours of the pairs that keep their order. */
function inGaps(p: Pairs, each: (a: readonly number[], b: readonly number[]) => void): void {
  const paired: number[] = [];
  for (let k = 0; k < p.to.length; k++) if (p.to[k] !== -1) paired.push(k);
  const kept = rising(paired.map((k) => p.to[k] ?? 0));
  const ends = [...paired.filter((_, k) => kept.has(k)).map((k): [number, number] => [k, p.to[k] ?? 0]), [p.to.length, p.from.length] as [number, number]];
  let [x, y] = [0, 0];
  for (const [i, j] of ends) {
    const [a, b]: [number[], number[]] = [[], []];
    for (; x < i; x++) if (p.to[x] === -1) a.push(x);
    for (; y < j; y++) if (p.from[y] === -1) b.push(y);
    [x, y] = [i + 1, j + 1];
    if (a.length > 0 && b.length > 0) each(a, b);
  }
}

/** Each filled line of the older sheet with the filled one of the newer it is, by their numbers. */
export function pairLines(old: readonly Line[], now: readonly Line[]): Map<number, number> {
  const p = new Pairs(old.length, now.length);
  // A line that is the same object in both has its word made once.
  const words = new Map(old.map((l) => [l, wordOf(l, null)] as const));
  const [a, b] = [old.map((l) => words.get(l) ?? ""), now.map((l) => words.get(l) ?? wordOf(l, null))];
  let top = 0;
  while (top < a.length && top < b.length && a[top] === b[top]) p.add(top, top++);
  for (let [i, j] = [a.length - 1, b.length - 1]; i >= top && j >= top && a[i] === b[j]; ) p.add(i--, j--);
  const word = (of: readonly string[]) => (k: number): string => of[k] ?? "";
  alike(p, left(p.to), left(p.from), word(a), word(b));
  let [x, y] = [left(p.to), left(p.from)];
  if (x.length > FEW && y.length > FEW) {
    const past = untelling(old, now, x, y);
    const less = (lines: readonly Line[]) => (k: number): string => {
      const l = lines[k];
      return l === undefined ? "" : wordOf(l, past);
    };
    if (past.size > 0) alike(p, x, y, less(old), less(now));
    [x, y] = [left(p.to), left(p.from)];
  }
  if (x.length > 0 && y.length > 0) {
    const worth = worths([old, now]);
    const wide = (lines: readonly Line[], of: readonly number[]): number => of.reduce((n, k) => n + (lines[k]?.at.length ?? 0), 0);
    inGaps(p, (i, j) => {
      if (wide(old, i) * j.length + wide(now, j) * i.length <= CELLS_LOOKED_AT) between(p, old, now, i, j, worth);
    });
    for (let k = 0; k < PASSES && anywhere(p, old, now, worth); k++);
  }
  return new Map([...p.to].flatMap((to, k) => (to === -1 ? [] : [[old[k]?.n ?? 0, now[to]?.n ?? 0] as const])));
}
