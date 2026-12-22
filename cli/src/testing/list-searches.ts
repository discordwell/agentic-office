// How much a command searches its lists: a step that looks each of a save's changes up in the list of them all takes
// time with their square, which a count of the items looked at shows where a clock, on a busy machine, does not.

/** Lists shorter than this cost nothing to go through. */
const LONG = 50;

/** How many items the searches of long lists look at while `run` runs: by item (includes, indexOf) and by test. */
export async function itemsSearched(run: () => Promise<unknown>): Promise<number> {
  let n = 0;
  const proto = Array.prototype as unknown as Record<string, (this: unknown[], ...a: unknown[]) => unknown>;
  const names = ["includes", "indexOf", "some", "find", "findIndex"] as const;
  const real = new Map(names.map((name) => [name, proto[name]] as const));
  const at = (list: unknown[], a: readonly unknown[]): number => Number(real.get("indexOf")?.apply(list, [...a]));
  for (const name of names) {
    const own = real.get(name);
    if (own === undefined) continue;
    proto[name] = function counted(this: unknown[], ...a: unknown[]): unknown {
      if (this.length < LONG) return own.apply(this, a);
      const [test, on] = a;
      if (typeof test !== "function" || name === "includes" || name === "indexOf") {
        const k = at(this, a);
        n += k < 0 ? this.length : k + 1;
        return own.apply(this, a);
      }
      const tested = (...x: unknown[]): unknown => {
        n++;
        return (test as (...y: unknown[]) => unknown).apply(on, x);
      };
      return own.apply(this, [tested]);
    };
  }
  try {
    await run();
  } finally {
    for (const [name, own] of real) if (own !== undefined) proto[name] = own;
  }
  return n;
}
