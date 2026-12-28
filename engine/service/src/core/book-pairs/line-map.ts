// Where each row, or each column, of a sheet stands in another version of it.

/** Lines `from` to `from + count - 1` of the older sheet are `to` and on in the newer one; null: they were taken out. */
export interface Run {
  readonly from: number;
  readonly count: number;
  readonly to: number | null;
}

/** Lines that stand in another order among the others: the older sheet's `first` to `last`, now `to` and on. */
export interface Reordered {
  readonly first: number;
  readonly last: number;
  readonly to: number;
}

export interface LineMap {
  /** Whether every line stands where it stood. */
  readonly same: boolean;
  /** The line of the newer sheet an older one is; null for one that was taken out. */
  to(n: number): number | null;
  /** The line of the older sheet a newer one was; null for one that was put in. */
  from(n: number): number | null;
  /** Whether an older line stands among the others in the order it had; no line does that is not there now. */
  stays(n: number): boolean;
  /**
   * The line that has an older one's place among those that are still there: its own, but in a list that was sorted, where
   * a reference from outside the list leads on. Null for one that was taken out.
   */
  place(n: number): number | null;
  /** Whether nothing stood on an older line. */
  isBlank(n: number): boolean;
  /** The lines that stand elsewhere or were taken out, `max` being the last one a sheet has. */
  runs(max: number): Run[];
}

/** The map that `pairs` make, older to newer, one to one: each line past the last pair goes as far as `past`. */
export function lineMap(pairs: ReadonlyMap<number, number>, stays: ReadonlySet<number> | null, oldEnd: number, newEnd: number, isBlank: (n: number) => boolean): LineMap {
  const [to, from] = [new Int32Array(oldEnd + 1), new Int32Array(newEnd + 1)];
  let same = oldEnd === newEnd;
  for (const [a, b] of pairs) {
    to[a] = b;
    from[b] = a;
    if (a !== b) same = false;
  }
  if (same) for (let n = 1; n <= oldEnd; n++) if (to[n] !== n) same = false;
  let places = to;
  if (stays !== null) {
    const now = to.filter((n) => n !== 0).sort();
    let k = 0;
    places = to.map((n) => (n === 0 ? 0 : (now[k++] ?? 0)));
  }
  const past = newEnd - oldEnd;
  const now = (n: number): number | null => (same ? n : n > oldEnd ? n + past : to[n] === 0 ? null : (to[n] ?? null));
  return {
    same,
    to: now,
    from: (n) => (same ? n : n > newEnd ? n - past : from[n] === 0 ? null : (from[n] ?? null)),
    stays: (n) => now(n) !== null && (stays === null || n > oldEnd || stays.has(n)),
    place: (n) => (same || n > oldEnd ? now(n) : places[n] === 0 ? null : (places[n] ?? null)),
    isBlank,
    runs: (max) => {
      if (same) return [];
      const out: { from: number; count: number; to: number | null }[] = [];
      for (let n = 1; n <= oldEnd; n++) {
        const is = now(n);
        if (is === n) continue;
        const last = out.at(-1);
        const goesOn = last !== undefined && last.from + last.count === n && (last.to === null ? is === null : is === last.to + last.count);
        if (goesOn) last.count++;
        else out.push({ from: n, count: 1, to: is });
      }
      if (past === 0) return out;
      const [first, count] = [oldEnd + 1, max - Math.max(oldEnd, newEnd)];
      const last = out.at(-1);
      if (last !== undefined && last.to !== null && last.from + last.count === first && last.to + last.count === first + past) last.count += count;
      else out.push({ from: first, count, to: first + past });
      return out;
    },
  };
}

export const SAME: Omit<LineMap, "isBlank"> = {
  same: true,
  to: (n) => n,
  from: (n) => n,
  stays: () => true,
  place: (n) => n,
  runs: () => [],
};

/** Of numbers in some order, the places of a longest run of them that rises. */
export function rising(values: readonly number[]): Set<number> {
  const tails: number[] = [];
  const before = new Int32Array(values.length).fill(-1);
  for (const [k, v] of values.entries()) {
    let [lo, hi] = [0, tails.length];
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if ((values[tails[mid] ?? 0] ?? 0) < v) lo = mid + 1;
      else hi = mid;
    }
    before[k] = lo === 0 ? -1 : (tails[lo - 1] ?? -1);
    tails[lo] = k;
  }
  const out = new Set<number>();
  for (let k = tails.at(-1) ?? -1; k >= 0; k = before[k] ?? -1) out.add(k);
  return out;
}
