// What is made of a part's tokens, and of what else goes into it, made once for as long as those are the same objects: a
// draft shares the tokens of every part a write did not touch with the draft before it.
interface Kept {
  readonly beside: readonly unknown[];
  readonly value: unknown;
}

const KEPT = new WeakMap<object, Map<string, Kept>>();

/** `make`'s answer, named `what`, for `of` and `beside`: the one it gave before where each of them is the same. */
export function once<T>(of: object, what: string, beside: readonly unknown[], make: () => T): T {
  const had = KEPT.get(of)?.get(what);
  if (had !== undefined && had.beside.length === beside.length && had.beside.every((x, k) => x === beside[k]))
    return had.value as T;
  const value = make();
  // Looked up again: `make` may have kept something else of the same object.
  const all = KEPT.get(of) ?? new Map<string, Kept>();
  all.set(what, { beside, value });
  KEPT.set(of, all);
  return value;
}

/** What `once` keeps under that name for `of` and `beside`, if it was made. */
export function madeOnce<T>(of: object, what: string, beside: readonly unknown[]): T | undefined {
  const had = KEPT.get(of)?.get(what);
  return had !== undefined && had.beside.length === beside.length && had.beside.every((x, k) => x === beside[k]) ? (had.value as T) : undefined;
}
