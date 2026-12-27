// Many finders ask the same of the same two files, which never change once read.

/** What a comparison of two files comes to, worked out once for them. */
export function onceFor<F extends object, T>(of: (was: F, now: F) => T): (was: F, now: F) => T {
  const known = new WeakMap<F, WeakMap<F, { readonly it: T }>>();
  return (was, now) => {
    const by = known.get(was) ?? new WeakMap<F, { readonly it: T }>();
    known.set(was, by);
    const had = by.get(now) ?? { it: of(was, now) };
    by.set(now, had);
    return had.it;
  };
}
