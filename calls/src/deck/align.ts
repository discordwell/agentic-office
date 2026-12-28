// Two lists of lines paired in their order: those that are the same first, then those between them that stand for one
// another.

/** Pairs of places in `a` and `b`, in order, the most for which `same` holds. */
export function common<A, B>(a: readonly A[], b: readonly B[], same: (x: A, y: B) => boolean): (readonly [number, number])[] {
  let [from, a1, b1] = [0, a.length, b.length];
  const out: (readonly [number, number])[] = [];
  while (from < a1 && from < b1 && same(a[from] as A, b[from] as B)) out.push([from, from++]);
  const tail: (readonly [number, number])[] = [];
  while (a1 > from && b1 > from && same(a[a1 - 1] as A, b[b1 - 1] as B)) tail.unshift([--a1, --b1]);
  const [n, m] = [a1 - from, b1 - from];
  if (n > 0 && m > 0) {
    const best = new Uint32Array((n + 1) * (m + 1));
    const at = (i: number, j: number): number => i * (m + 1) + j;
    const eq = (i: number, j: number): boolean => same(a[from + i] as A, b[from + j] as B);
    for (let i = n - 1; i >= 0; i--)
      for (let j = m - 1; j >= 0; j--)
        best[at(i, j)] = eq(i, j) ? (best[at(i + 1, j + 1)] ?? 0) + 1 : Math.max(best[at(i + 1, j)] ?? 0, best[at(i, j + 1)] ?? 0);
    for (let [i, j] = [0, 0]; i < n && j < m;) {
      if (eq(i, j) && best[at(i, j)] === (best[at(i + 1, j + 1)] ?? 0) + 1) out.push([from + i++, from + j++]);
      else if ((best[at(i + 1, j)] ?? 0) >= (best[at(i, j + 1)] ?? 0)) i++;
      else j++;
    }
  }
  return [...out, ...tail];
}

/** How alike two texts are, 0 to 1, by the words they share. */
export function likeness(a: string, b: string): number {
  const words = (s: string): string[] => s.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];
  const [x, y] = [words(a), words(b)];
  if (x.length === 0 || y.length === 0) return a === b ? 1 : 0;
  const left = new Map<string, number>();
  for (const w of x) left.set(w, (left.get(w) ?? 0) + 1);
  let n = 0;
  for (const w of y) {
    const k = left.get(w) ?? 0;
    if (k > 0) left.set(w, k - 1), n++;
  }
  return (2 * n) / (x.length + y.length);
}

/**
 * Each place of `b` with its place in `a`, null for a new one: the same texts in order, then, of what is left between two
 * of those, the likest, and those that are left over in their order.
 */
export function paired(a: readonly string[], b: readonly string[]): (number | null)[] {
  const out: (number | null)[] = b.map(() => null);
  const same = [[-1, -1] as const, ...common(a, b, (x, y) => x === y), [a.length, b.length] as const];
  for (const [i, j] of same) if (j >= 0 && j < b.length) out[j] = i;
  for (let k = 0; k + 1 < same.length; k++) {
    const [[i0, j0], [i1, j1]] = [same[k] ?? [0, 0], same[k + 1] ?? [0, 0]];
    let olds = Array.from({ length: i1 - i0 - 1 }, (_, n) => i0 + 1 + n);
    const news = Array.from({ length: j1 - j0 - 1 }, (_, n) => j0 + 1 + n);
    if (olds.length === 0 || news.length === 0) continue;
    const alike = common(olds, news, (i, j) => likeness(a[i] ?? "", b[j] ?? "") >= 0.4);
    const taken = new Set<number>();
    for (const [x, y] of alike) (out[news[y] ?? 0] = olds[x] ?? null), taken.add(olds[x] ?? -1);
    olds = olds.filter((i) => !taken.has(i));
    // One for one, where as many are gone as are new: each stands for the one at its place.
    const free = news.filter((j) => out[j] === null);
    if (olds.length === free.length) free.forEach((j, n) => (out[j] = olds[n] ?? null));
  }
  return out;
}

/** The places in `now`, a list of places in a list before, that keep their order: the longest run of them that does. */
export function inOrder(now: readonly number[]): ReadonlySet<number> {
  const sorted = [...now].sort((x, y) => x - y);
  return new Set(common(sorted, now, (x, y) => x === y).map(([, j]) => j));
}
