// What is worked out of a block, kept with it. A document is a value, and so is each part of it: a block no write
// touched is the same object in every draft, and what is made of it by the same things is the same again.
import type { Steps } from "@agentic-office/contracts/turns";

/**
 * For each object, what `make` last made of it, given again while all it was made by is the same. `by` names everything
 * else `make` reads. Nobody changes what it gives.
 */
export function keptWith<T>(): (of: object, by: readonly unknown[], make: () => T) => T {
  const kept = new WeakMap<object, { readonly by: readonly unknown[]; readonly made: T }>();
  return (of, by, make) => {
    const had = kept.get(of);
    if (had !== undefined && had.by.length === by.length && had.by.every((x, k) => Object.is(x, by[k]))) return had.made;
    const made = make();
    kept.set(of, { by, made });
    return made;
  };
}

/** For each object and name, what `make` made of them once: for what is read of the object by the name alone. */
export function keptBy<T>(): (of: object, name: string, make: () => T) => T {
  const kept = new WeakMap<object, Map<string, { readonly made: T }>>();
  return (of, name, make) => {
    const names = kept.get(of) ?? new Map<string, { readonly made: T }>();
    kept.set(of, names);
    const had = names.get(name) ?? { made: make() };
    names.set(name, had);
    return had.made;
  };
}

/** Whether two values of plain objects, lists and simple values say the same. */
function alike(a: unknown, b: unknown): boolean {
  if (Object.is(a, b)) return true;
  if (typeof a !== "object" || typeof b !== "object" || a === null || b === null || Array.isArray(a) !== Array.isArray(b)) return false;
  const [x, y] = [a as Record<string, unknown>, b as Record<string, unknown>];
  const keys = Object.keys(x);
  return keys.length === Object.keys(y).length && keys.every((k) => k in y && alike(x[k], y[k]));
}

/** For each object, what was last made of it, given again where what is made now says the same: a value of plain objects and lists. */
export function sameAsBefore<T>(): (of: object, made: T) => T {
  const kept = new WeakMap<object, T>();
  return (of, made) => {
    const had = kept.get(of);
    if (had !== undefined && alike(had, made)) return had;
    kept.set(of, made);
    return made;
  };
}

/** About so many blocks make a run. */
const RUN = 128;
/** Lists of the same blocks, one without the cells of its tables, may each begin a run of its own with a block. */
const LISTS = 3;

/**
 * Cuts blocks into runs, each the very run it was in an earlier draft where it holds the same blocks. `begins`: whether a
 * run may begin with the block at a place.
 */
export function cutter<B extends object>(): (blocks: readonly B[], begins?: (at: number) => boolean) => readonly (readonly B[])[] {
  const starting = new WeakMap<B, readonly (readonly B[])[]>();
  const cut = new WeakMap<readonly B[], readonly (readonly B[])[]>();
  return (blocks, begins = () => true) => {
    const had = cut.get(blocks);
    if (had !== undefined) return had;
    const ends = (at: number): boolean => at >= blocks.length || begins(at);
    const out: (readonly B[])[] = [];
    for (let i = 0; i < blocks.length; ) {
      const first = blocks[i] as B;
      const were = starting.get(first) ?? [];
      let run = were.find((was) => was.every((b, k) => b === blocks[i + k]) && ends(i + was.length));
      if (run === undefined) {
        let j = i + 1;
        while (!ends(j) || (j < blocks.length && j - i < RUN && !starting.has(blocks[j] as B))) j++;
        run = blocks.slice(i, j);
        starting.set(first, [run, ...were.slice(0, LISTS - 1)]);
      }
      out.push(run);
      i += run.length;
    }
    cut.set(blocks, out);
    return out;
  };
}
const runsOf = cutter<object>();

type ByRun<T> = (blocks: readonly object[], beside: readonly (readonly unknown[])[], by: readonly unknown[], make: (from: number, to: number) => T) => Generator<T>;

function overRuns<T>(placed: boolean): ByRun<T> {
  const kept = keptWith<T>();
  return function* (blocks, beside, by, make) {
    let next = 0;
    for (const run of runsOf(blocks)) {
      const [from, to] = [next, next + run.length];
      next = to;
      const own = beside.length === 0 && !placed ? by : [...by, ...(placed ? [from] : []), ...beside.flatMap((xs) => xs.slice(from, to))];
      yield kept(run, own, () => make(from, to));
    }
  };
}

/**
 * What `make` makes of each run of the blocks, one by one in their order: of those from `from` to `to`, with what stands
 * at the same places in each list of `beside`. As in keptWith, `by` names everything else it reads. What it makes names
 * no block by its place, which a block put in before it changes.
 */
export const keptByRun = <T>(): ByRun<T> => overRuns(false);
/** keptByRun, for what names blocks by their places. */
export const keptInPlace = <T>(): ByRun<T> => overRuns(true);

/** As keptWith, where `make` works in steps. Of two calls that make it side by side, both have what the first one made. */
export function keptSteps<T>(): (of: object, by: readonly unknown[], make: () => Steps<T>) => Steps<T> {
  const kept = new WeakMap<object, { readonly by: readonly unknown[]; readonly made: T }>();
  const held = (of: object, by: readonly unknown[]): { readonly made: T } | undefined => {
    const had = kept.get(of);
    return had !== undefined && had.by.length === by.length && had.by.every((x, k) => Object.is(x, by[k])) ? had : undefined;
  };
  return function* (of, by, make) {
    const had = held(of, by);
    if (had !== undefined) return had.made;
    const made = yield* make();
    const first = held(of, by);
    if (first !== undefined) return first.made;
    kept.set(of, { by, made });
    return made;
  };
}

/** A map put together of parts, with those it was last put together of whole. */
interface Whole {
  readonly parts: ReadonlySet<object>;
  readonly all: ReadonlyMap<unknown, unknown>;
}
const WHOLE = new WeakMap<object, Whole>();
/** So many parts may be others before a map is put together whole again. */
const OTHERS = 32;
const GONE = Symbol();

/** A map as an earlier one of the same parts but a few: `over` holds what those few change of it. */
class Joined<K, V> implements ReadonlyMap<K, V> {
  readonly size: number;
  private readonly parts: readonly ReadonlyMap<K, V>[];
  private readonly all: ReadonlyMap<K, V>;
  private readonly over: ReadonlyMap<K, V | typeof GONE>;
  constructor(parts: readonly ReadonlyMap<K, V>[], all: ReadonlyMap<K, V>, over: ReadonlyMap<K, V | typeof GONE>) {
    this.parts = parts;
    this.all = all;
    this.over = over;
    this.size = parts.reduce((n, p) => n + p.size, 0);
  }
  get(key: K): V | undefined {
    const own = this.over.get(key);
    return own === undefined ? this.all.get(key) : own === GONE ? undefined : (own as V);
  }
  has(key: K): boolean {
    const own = this.over.get(key);
    return own === undefined ? this.all.has(key) : own !== GONE;
  }
  *entries(): MapIterator<[K, V]> {
    for (const p of this.parts) yield* p;
  }
  *keys(): MapIterator<K> {
    for (const p of this.parts) yield* p.keys();
  }
  *values(): MapIterator<V> {
    for (const p of this.parts) yield* p.values();
  }
  [Symbol.iterator](): MapIterator<[K, V]> {
    return this.entries();
  }
  forEach(each: (value: V, key: K, map: ReadonlyMap<K, V>) => void): void {
    for (const p of this.parts) p.forEach((v, k) => each(v, k, this));
  }
}

const PARTS = new WeakMap<object, readonly ReadonlyMap<unknown, unknown>[]>();
/** The maps one was joined of, the very ones; itself where it was not. */
export const partsOf = <K, V>(map: ReadonlyMap<K, V>): readonly ReadonlyMap<K, V>[] =>
  (PARTS.get(map) as readonly ReadonlyMap<K, V>[] | undefined) ?? [map];

const joinedBy = keptWith<unknown>();
/**
 * Maps as one, in their order: no two hold the same key, and none holds undefined. Each is what a run was made into, and
 * only those of the runs that are others than before are read.
 */
export function joined<K, V>(maps: readonly ReadonlyMap<K, V>[]): ReadonlyMap<K, V> {
  const parts = maps.filter((m) => m.size > 0);
  const [first] = parts;
  if (first === undefined) return new Map();
  if (parts.length === 1) return first;
  const all = joinedBy(first, parts, () => joinedAnew(parts)) as ReadonlyMap<K, V>;
  PARTS.set(all, parts);
  return all;
}

function joinedAnew<K, V>(parts: readonly ReadonlyMap<K, V>[]): ReadonlyMap<K, V> {
  const whole = parts.map((p) => WHOLE.get(p)).find((w) => w !== undefined);
  if (whole !== undefined) {
    const now = new Set<object>(parts);
    const came = parts.filter((p) => !whole.parts.has(p));
    const left = ([...whole.parts] as ReadonlyMap<K, V>[]).filter((p) => !now.has(p));
    if (came.length + left.length <= OTHERS) {
      const over = new Map<K, V | typeof GONE>();
      for (const p of left) for (const k of p.keys()) over.set(k, GONE);
      for (const p of came) for (const [k, v] of p) over.set(k, v);
      return new Joined(parts, whole.all as ReadonlyMap<K, V>, over);
    }
  }
  const all = new Map<K, V>();
  for (const p of parts) for (const [k, v] of p) all.set(k, v);
  const made = { parts: new Set<object>(parts), all };
  for (const p of parts) WHOLE.set(p, made);
  return all;
}

/** The places of the blocks that `is` is true of, which it tells by the block alone. */
export function placesByRun<B extends object>(is: (block: B) => boolean): (blocks: readonly B[]) => number[] {
  const runs = keptByRun<{ readonly size: number; readonly at: readonly number[] }>();
  return (blocks) => {
    let from = 0;
    return [...runs(blocks, [], [], (a, b) => ({ size: b - a, at: blocks.slice(a, b).flatMap((x, k) => (is(x) ? [k] : [])) }))].flatMap(({ size, at }) => {
      const start = from;
      from += size;
      return at.map((k) => start + k);
    });
  };
}
