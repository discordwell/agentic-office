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
const RUNS = new WeakMap<object, readonly object[]>();
const CUT = new WeakMap<readonly object[], readonly (readonly object[])[]>();

/** The blocks in runs, each the very run it was in an earlier draft where it holds the same blocks. */
function runsOf<B extends object>(blocks: readonly B[]): readonly (readonly B[])[] {
  const had = CUT.get(blocks);
  if (had !== undefined) return had as readonly (readonly B[])[];
  const out: (readonly B[])[] = [];
  for (let i = 0; i < blocks.length; ) {
    const first = blocks[i] as B;
    const was = RUNS.get(first) as readonly B[] | undefined;
    let run = was !== undefined && was.every((b, k) => b === blocks[i + k]) ? was : null;
    if (run === null) {
      let j = i + 1;
      while (j < blocks.length && j - i < RUN && !RUNS.has(blocks[j] as B)) j++;
      run = blocks.slice(i, j);
      RUNS.set(first, run);
    }
    out.push(run);
    i += run.length;
  }
  CUT.set(blocks, out);
  return out;
}

/**
 * What `make` makes of each run of the blocks, in their order: of those from `from` to `to`, with what stands at the same
 * places in each list of `beside`. As in keptWith, `by` names everything else it reads.
 */
export function keptByRun<T>(): (blocks: readonly object[], beside: readonly (readonly unknown[])[], by: readonly unknown[], make: (from: number, to: number) => T) => Generator<T> {
  const kept = keptWith<T>();
  return function* (blocks, beside, by, make) {
    let from = 0;
    for (const run of runsOf(blocks)) {
      const [at, to] = [from, from + run.length];
      from = to;
      yield kept(run, beside.length === 0 ? by : [...by, ...beside.flatMap((xs) => xs.slice(at, to))], () => make(at, to));
    }
  };
}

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
