// The lines that stand elsewhere than before, though their words are the same: of the lines the two files share, those
// out of the others' order. One that an edit names is the one that moved, and not the lines it went past.
import { increasing } from "@agentic-office/service/core";
import { within, type Laid, type Layout } from "../layout.ts";

/** `was`: each line of `after` that the file given had, by its line there. `named`: the edits name it. */
export function movedLines(before: Layout, after: Layout, was: ReadonlyMap<Laid, Laid>, named: (old: Laid) => boolean): ReadonlySet<Laid> {
  const at = new Map(before.lines.map((l, k) => [l, k] as const));
  const shared = after.lines.flatMap((l, k) => {
    const old = was.get(l);
    return old === undefined ? [] : [{ l, old, pair: [k, at.get(old) ?? 0] as [number, number] }];
  });
  if (shared.every((x, k) => k === 0 || (shared[k - 1]?.pair[1] ?? 0) < x.pair[1])) return new Set();
  const fixed = new Set(increasing(shared.filter((x) => !named(x.old)).map((x) => x.pair)).map(([k]) => k));
  // A line an edit names moved only where it stands out of the order of those that stay.
  const stay = shared.filter((x) => fixed.has(x.pair[0]));
  const crosses = (x: (typeof shared)[number]): boolean => stay.some((y) => y.pair[0] < x.pair[0] !== y.pair[1] < x.pair[1]);
  const moved = shared.filter((x) => (named(x.old) ? crosses(x) : !fixed.has(x.pair[0]))).map((x) => x.l);
  // A table's rows go with it.
  return new Set(moved.filter((l) => !moved.some((of) => within(l, of))));
}
