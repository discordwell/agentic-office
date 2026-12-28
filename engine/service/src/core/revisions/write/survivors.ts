// Which elements of a part survive a rewrite, by their order among elements of one name, so a block the view shows
// before and after a review keeps its anchor: the n-th w:p after the review is the old w:p at survivors[n].
import { placesOf, type Named } from "../../wml/index.ts";

/** The element names a view block's source can be. */
export const IDENTITY_NAMES: readonly string[] = ["w:p", "w:tbl", "w:tr", "w:tc", "w:sdt"];

/** The order of the element at token `el` among the elements of its name, or -1 where none of the name stands there. */
export function nthOf(n: Named, name: string, el: number): number {
  const places = placesOf(n, name);
  const k = firstNot(places, (at) => at < el);
  return places[k] === el ? k : -1;
}

/** The index of the first of a list that `before` does not hold for, which it holds for all before; its length for none. */
function firstNot(list: readonly number[], before: (x: number) => boolean): number {
  let [lo, hi] = [0, list.length];
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (before(list[mid] ?? 0)) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

export class Survivors {
  /** By name: the old ordinal of each element that is still there, in order; no list while none has gone or moved. */
  private readonly byName = new Map<string, number[]>();
  /** How many of each name there were. */
  private readonly counts: ReadonlyMap<string, number>;
  /** False once words have gone up into another cell (moveUp). */
  private inOrder = true;

  constructor(n: Named) {
    this.counts = new Map(IDENTITY_NAMES.map((name) => [name, placesOf(n, name).length] as const));
  }

  /** Drops the elements of `n` (the part as it is now) whose start lies in one of the ranges [from, to). */
  remove(n: Named, ranges: readonly { readonly from: number; readonly to: number }[]): void {
    for (const name of IDENTITY_NAMES) {
      const places = placesOf(n, name);
      const gone = new Set<number>();
      for (const { from, to } of ranges)
        for (let k = firstNot(places, (i) => (n.t.start[i] ?? 0) < from); k < places.length && (n.t.start[places[k] ?? 0] ?? 0) < to; k++) gone.add(k);
      if (gone.size > 0) this.byName.set(name, this.listOf(name).filter((_, i) => !gone.has(i)));
    }
  }

  private listOf(name: string): number[] {
    return this.byName.get(name) ?? Array.from({ length: this.counts.get(name) ?? 0 }, (_, k) => k);
  }

  /**
   * The elements of `n` that start in [from, to) stand at offset `at`, before them, and those that start in `gone`, just
   * before `at`, are no more; one new paragraph is where they stood.
   */
  moveUp(
    n: Named,
    { from, to }: { readonly from: number; readonly to: number },
    at: number,
    gone: number,
  ): void {
    this.inOrder = false;
    for (const name of IDENTITY_NAMES) {
      const list = this.listOf(name);
      const parts: number[][] = [[], [], [], []];
      for (const [ordinal, token] of placesOf(n, name).entries()) {
        const start = n.t.start[token] ?? 0;
        if (start >= gone && start < at) continue;
        const part = start < at ? 0 : start < from ? 2 : start < to ? 1 : 3;
        parts[part]?.push(list[ordinal] ?? -1);
      }
      const [before = [], moved = [], between = [], after = []] = parts;
      const fresh = name === "w:p" ? [-1] : [];
      this.byName.set(name, [...before, ...moved, ...between, ...fresh, ...after]);
    }
  }

  /** Whether each element of the name is there still, where it was among them. */
  all(name: string): boolean {
    return !this.byName.has(name);
  }

  /** The old ordinal of the element that is now the `current`-th of its name. */
  old(name: string, current: number): number | undefined {
    const list = this.byName.get(name);
    if (list !== undefined) return list[current];
    return current >= 0 && current < (this.counts.get(name) ?? 0) ? current : undefined;
  }

  /** The current ordinal of an old element, or -1 when it is gone. Found by halves, where the list is in order. */
  now(name: string, old: number): number {
    const list = this.byName.get(name);
    if (list === undefined) return old < (this.counts.get(name) ?? 0) ? old : -1;
    if (!this.inOrder) return list.indexOf(old);
    const k = firstNot(list, (x) => x < old);
    return list[k] === old ? k : -1;
  }
}
