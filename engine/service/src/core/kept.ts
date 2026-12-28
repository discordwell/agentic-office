// What is worked out of a block, kept with it. A document is a value, and so is each part of it: a block no write
// touched is the same object in every draft, and what is made of it by the same things is the same again.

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
