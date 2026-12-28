import { increasing } from "../../../core/compare/align.ts";

/** The most lines a save moves beyond the agent's own moves to keep such a line in place; past it, the line is refused. */
const AROUND = 20;

/** The heaviest run of the pairs, taken in a's order, whose b indexes increase; pair k weighs weight(k). */
function heaviest(
  pairs: readonly (readonly [number, number])[],
  weight: (k: number) => number,
): [number, number][] {
  const size = pairs.reduce((m, [, j]) => Math.max(m, j + 1), 0);
  // A Fenwick tree over b's indexes: the heaviest run so far that ends below each index, and its last pair.
  const tree = Array.from({ length: size + 1 }, () => ({ w: 0, k: -1 }));
  const prev: number[] = [];
  const total: number[] = [];
  pairs.forEach(([, j], k) => {
    let best = { w: 0, k: -1 };
    for (let i = j; i > 0; i -= i & -i) if ((tree[i]?.w ?? 0) > best.w) best = tree[i] ?? best;
    const w = best.w + weight(k);
    total[k] = w;
    prev[k] = best.k;
    for (let i = j + 1; i <= size; i += i & -i) if (w > (tree[i]?.w ?? 0)) tree[i] = { w, k };
  });
  let top = -1;
  total.forEach((w, k) => {
    if (top < 0 || w > (total[top] ?? 0)) top = k;
  });
  const out: [number, number][] = [];
  for (let k = top; k >= 0; k = prev[k] ?? -1) {
    const p = pairs[k];
    if (p !== undefined) out.push([p[0], p[1]]);
  }
  return out.reverse();
}

/**
 * The longest run of pairs in order, and of several the one with the most of the lines `rather` left; when it leaves out a line that cannot move (`fixed`, by b's index), the run that
 * keeps the most such lines, and the most others beside them, unless that moves more than AROUND lines more.
 */
export function spineOf(
  pairs: readonly (readonly [number, number])[],
  fixed: (j: number) => boolean,
  rather: (j: number) => boolean = () => false,
): [number, number][] {
  const first = increasing(pairs);
  const has = new Set(first.map(([, j]) => j));
  const light = (k: number): number => (rather(pairs[k]?.[1] ?? -1) ? 1 + 1 / (pairs.length + 1) : 1);
  const plain = pairs.every(([, j]) => has.has(j) || !rather(j)) ? first : heaviest(pairs, light);
  const on = new Set(plain.map(([, j]) => j));
  if (pairs.every(([, j]) => on.has(j) || !fixed(j))) return plain;
  const heavy = heaviest(pairs, (k) => (fixed(pairs[k]?.[1] ?? -1) ? pairs.length + 1 : light(k)));
  return plain.length - heavy.length <= AROUND ? heavy : plain;
}
