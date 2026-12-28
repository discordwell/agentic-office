// Which elements of a part survive a rewrite, by their order among elements of one name, so a block the view shows
// before and after a review keeps its anchor: the n-th w:p after the review is the old w:p at survivors[n].
import type { Named } from "../../wml/index.ts";
import { TOKEN } from "../../xml/index.ts";

/** The element names a view block's source can be. */
export const IDENTITY_NAMES: readonly string[] = ["w:p", "w:tbl", "w:tr", "w:tc", "w:sdt"];

/** Each element of a name, by token index, mapped to its order among elements of that name. */
export function ordinals(n: Named, name: string): Map<number, number> {
  const out = new Map<number, number>();
  for (let i = 0; i < n.t.count; i++) {
    const kind = n.t.kind[i];
    if ((kind === TOKEN.start || kind === TOKEN.empty) && n.name[i] === name) out.set(i, out.size);
  }
  return out;
}

export class Survivors {
  /** By name: the old ordinal of each element that is still there, in order. */
  private readonly byName = new Map<string, number[]>();
  /** False once words have gone up into another cell (moveUp). */
  private inOrder = true;

  constructor(n: Named) {
    for (const name of IDENTITY_NAMES) this.byName.set(name, [...ordinals(n, name).values()]);
  }

  /** Drops the elements of `n` (the part as it is now) whose start lies in one of the ranges [from, to). */
  remove(n: Named, ranges: readonly { readonly from: number; readonly to: number }[]): void {
    const sorted = [...ranges].sort((a, b) => a.from - b.from);
    for (const name of IDENTITY_NAMES) {
      const gone = new Set<number>();
      let k = 0;
      let reach = -1;
      for (const [token, ordinal] of ordinals(n, name)) {
        const at = n.t.start[token] ?? 0;
        for (; k < sorted.length && (sorted[k]?.from ?? 0) <= at; k++)
          reach = Math.max(reach, sorted[k]?.to ?? 0);
        if (at < reach) gone.add(ordinal);
      }
      this.byName.set(
        name,
        (this.byName.get(name) ?? []).filter((_, i) => !gone.has(i)),
      );
    }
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
      const list = this.byName.get(name) ?? [];
      const parts: number[][] = [[], [], [], []];
      for (const [token, ordinal] of ordinals(n, name)) {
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

  /** The old ordinal of the element that is now the `current`-th of its name. */
  old(name: string, current: number): number | undefined {
    return this.byName.get(name)?.[current];
  }

  /** The current ordinal of an old element, or -1 when it is gone. Found by halves, where the list is in order. */
  now(name: string, old: number): number {
    const list = this.byName.get(name) ?? [];
    if (!this.inOrder) return list.indexOf(old);
    let [lo, hi] = [0, list.length];
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if ((list[mid] ?? 0) < old) lo = mid + 1;
      else hi = mid;
    }
    return list[lo] === old ? lo : -1;
  }
}
