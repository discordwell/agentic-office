// Block alignment, after the pipeline Docxodus's design document describes: a shared anchor pairs its blocks first;
// blocks whose content is unique on both sides form a spine in order; each gap between spine pairs fills in order
// from both ends, and the rest pair by similarity. What stays unpaired is inserted or deleted. Blocks pair only with
// blocks of their class and depth.
import type { Item as SideItem } from "./sides.ts";

/** What the alignment reads of a block, so the bring's blocks (core/bring) align as the compare's do. */
export type Item = Pick<
  SideItem,
  "index" | "anchor" | "cls" | "nested" | "text" | "key" | "row" | "column"
>;

/** a's item index to b's. */
export type Pairs = Map<number, number>;

/** Below this share of words in common, two blocks of a gap are not taken for one block changed. */
const MIN_SIMILARITY = 0.3;
/** A gap larger than this many block pairs is not paired by similarity, so a compare stays linear in practice. */
const MAX_GAP_CELLS = 250_000;

const compatible = (x: Item, y: Item): boolean => x.cls === y.cls && x.nested === y.nested;

/** The longest run of the pairs, taken in a's order, whose b indexes increase. */
export function increasing(pairs: readonly (readonly [number, number])[]): [number, number][] {
  const tails: number[] = [];
  const prev: number[] = [];
  const jOf = (k: number | undefined): number => pairs[k ?? -1]?.[1] ?? -1;
  pairs.forEach(([, j], k) => {
    let lo = 0;
    let hi = tails.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (jOf(tails[mid]) < j) lo = mid + 1;
      else hi = mid;
    }
    prev[k] = lo > 0 ? (tails[lo - 1] ?? -1) : -1;
    tails[lo] = k;
  });
  const out: [number, number][] = [];
  for (let k = tails.at(-1) ?? -1; k >= 0; k = prev[k] ?? -1) {
    const p = pairs[k];
    if (p !== undefined) out.push([p[0], p[1]]);
  }
  return out.reverse();
}

function byAnchor(a: readonly Item[], b: readonly Item[], pairs: Pairs): void {
  const at = new Map<string, Item>();
  for (const y of b) if (y.anchor !== null) at.set(y.anchor, y);
  for (const x of a) {
    const y = x.anchor === null ? undefined : at.get(x.anchor);
    if (y !== undefined && compatible(x, y)) pairs.set(x.index, y.index);
  }
}

/** Unpaired items whose key occurs once on each side, as candidate pairs in a's order. */
function uniques(
  a: readonly Item[],
  b: readonly Item[],
  pairs: Pairs,
  taken: ReadonlySet<number>,
): [number, number][] {
  const count = (items: readonly Item[], free: (x: Item) => boolean): Map<string, Item | null> => {
    const m = new Map<string, Item | null>();
    for (const x of items) if (free(x)) m.set(x.key, m.has(x.key) ? null : x);
    return m;
  };
  const inA = count(a, (x) => !pairs.has(x.index));
  const inB = count(b, (y) => !taken.has(y.index));
  const out: [number, number][] = [];
  for (const [key, x] of inA) {
    const y = inB.get(key);
    if (x !== null && y !== null && y !== undefined && compatible(x, y))
      out.push([x.index, y.index]);
  }
  return out.sort((p, q) => p[0] - q[0]);
}

export interface Bag {
  readonly words: ReadonlyMap<string, number>;
  readonly size: number;
}

const WORD = /[^\s⇥↵]+|[⇥↵]/gu;

/** A block's words as a bag, as `similarity` compares them. */
export function bagOf(text: string): Bag {
  const words = new Map<string, number>();
  let size = 0;
  for (const m of text.matchAll(WORD)) {
    words.set(m[0], (words.get(m[0]) ?? 0) + 1);
    size++;
  }
  return { words, size };
}

/** The Dice coefficient of two blocks' words: 1 for the same words in any order, 0 for none in common. */
export function similarity(x: Bag, y: Bag): number {
  if (x.size === 0 || y.size === 0) return x.size === y.size ? 1 : 0;
  let common = 0;
  for (const [w, n] of x.words) common += Math.min(n, y.words.get(w) ?? 0);
  return (2 * common) / (x.size + y.size);
}

/** The pairs (i, j), increasing in both, whose scores sum to the most: a weighted longest common subsequence. */
function bestPairing(
  p: number,
  q: number,
  score: (i: number, j: number) => number,
): [number, number][] {
  const w = q + 1;
  const dp = new Float64Array((p + 1) * w);
  const sims = new Float64Array(p * q);
  const at = (i: number, j: number): number => dp[i * w + j] ?? 0;
  for (let i = p - 1; i >= 0; i--)
    for (let j = q - 1; j >= 0; j--) {
      const s = score(i, j);
      sims[i * q + j] = s;
      const skip = Math.max(at(i + 1, j), at(i, j + 1));
      dp[i * w + j] = s > 0 ? Math.max(skip, at(i + 1, j + 1) + s) : skip;
    }
  const out: [number, number][] = [];
  for (let i = 0, j = 0; i < p && j < q;) {
    const s = sims[i * q + j] ?? 0;
    if (s > 0 && at(i, j) === at(i + 1, j + 1) + s) out.push([i++, j++]);
    else if (at(i, j) === at(i + 1, j)) i++;
    else j++;
  }
  return out;
}

class Gap {
  private readonly bags = new Map<Item, Bag>();

  private readonly pairs: Pairs;
  private readonly taken: Set<number>;

  constructor(pairs: Pairs, taken: Set<number>) {
    this.pairs = pairs;
    this.taken = taken;
  }

  private pair(x: Item, y: Item): void {
    this.pairs.set(x.index, y.index);
    this.taken.add(y.index);
  }

  private bag(x: Item): Bag {
    let bag = this.bags.get(x);
    if (bag === undefined) {
      bag = bagOf(x.text);
      this.bags.set(x, bag);
    }
    return bag;
  }

  /** Same content at both ends of the gap pairs in order, so a repeated block keeps its place. */
  private ends(xs: Item[], ys: Item[]): void {
    while (xs.length > 0 && ys.length > 0) {
      const [x, y] = [xs[0], ys[0]];
      if (x === undefined || y === undefined || x.key !== y.key || !compatible(x, y)) break;
      this.pair(x, y);
      xs.shift();
      ys.shift();
    }
    while (xs.length > 0 && ys.length > 0) {
      const [x, y] = [xs.at(-1), ys.at(-1)];
      if (x === undefined || y === undefined || x.key !== y.key || !compatible(x, y)) break;
      this.pair(x, y);
      xs.pop();
      ys.pop();
    }
  }

  /** The order-keeping pairing of the middle with the most similarity in total. */
  private bySimilarity(xs: readonly Item[], ys: readonly Item[]): void {
    if (xs.length === 0 || ys.length === 0 || xs.length * ys.length > MAX_GAP_CELLS) return;
    const score = (i: number, j: number): number => {
      const [x, y] = [xs[i], ys[j]];
      if (x === undefined || y === undefined || !compatible(x, y)) return 0;
      const s = similarity(this.bag(x), this.bag(y));
      return s >= MIN_SIMILARITY ? s : 0;
    };
    for (const [i, j] of bestPairing(xs.length, ys.length, score)) {
      const [x, y] = [xs[i], ys[j]];
      if (x !== undefined && y !== undefined) this.pair(x, y);
    }
  }

  /** True when pairing x with y keeps every pair of the gap on the same side of both. */
  private inOrder(xs: readonly Item[], x: Item, y: Item): boolean {
    return xs.every((o) => {
      const j = this.pairs.get(o.index);
      return j === undefined || o.index < x.index === j < y.index;
    });
  }

  fill(xs: Item[], ys: Item[]): void {
    this.ends(xs, ys);
    this.bySimilarity(xs, ys);
    // Tables and rows left over in equal numbers are the same tables and rows with their cells changed: their cells
    // then pair as blocks of those rows (keepCells).
    for (const cls of ["table", "row"] as const) {
      const restA = xs.filter((x) => x.cls === cls && !this.pairs.has(x.index));
      const restB = ys.filter((y) => y.cls === cls && !this.taken.has(y.index));
      if (restA.length === restB.length)
        restA.forEach((x, k) => {
          const y = restB[k];
          if (y !== undefined && compatible(x, y) && this.inOrder(xs, x, y)) this.pair(x, y);
        });
    }
    const restA = xs.filter((x) => x.cls === "text" && !this.pairs.has(x.index));
    const restB = ys.filter((y) => y.cls === "text" && !this.taken.has(y.index));
    // One block in, one block out, at one place: that block was rewritten, whatever its words.
    const [x, y] = [restA[0], restB[0]];
    if (restA.length === 1 && restB.length === 1 && x !== undefined && y !== undefined)
      if (compatible(x, y) && this.inOrder(xs, x, y)) this.pair(x, y);
  }
}

/** A pair inside a table holds only when its rows pair and it sits in the same cell of them. */
function keepCells(a: readonly Item[], b: readonly Item[], pairs: Pairs): void {
  for (const [i, j] of pairs) {
    const [x, y] = [a[i], b[j]];
    if (x === undefined || y === undefined || (x.row < 0 && y.row < 0)) continue;
    if (x.row < 0 || y.row < 0 || pairs.get(x.row) !== y.row || x.column !== y.column)
      pairs.delete(i);
  }
}

/** Whether each block of the one stands in the other at its place, under its anchor: then each pairs with the one there. */
export const inStep = (a: readonly Item[], b: readonly Item[]): boolean =>
  a.length === b.length &&
  a.every((x, k) => {
    const y = b[k];
    if (x === y) return x.anchor !== null;
    return y !== undefined && x.anchor !== null && x.anchor === y.anchor && x.row === y.row && x.column === y.column && compatible(x, y);
  });

/** `lineage`: the two versions' anchor maps are of one lineage (lineage.ts), so a shared anchor pairs its blocks. */
export function align(a: readonly Item[], b: readonly Item[], lineage: boolean): Pairs {
  if (lineage && inStep(a, b)) return new Map(a.map((x) => [x.index, x.index]));
  const pairs: Pairs = new Map();
  if (lineage) byAnchor(a, b, pairs);
  const taken = new Set(pairs.values());
  const anchored = [...pairs].sort((p, q) => p[0] - q[0]);
  const candidates = uniques(a, b, pairs, taken);
  const chain = increasing([...anchored, ...candidates].sort((p, q) => p[0] - q[0]));
  for (const [i, j] of chain) {
    pairs.set(i, j);
    taken.add(j);
  }
  const gap = new Gap(pairs, taken);
  let [ai, bj] = [0, 0];
  for (const [i, j] of [...chain, [a.length, b.length] as const]) {
    gap.fill(
      a.slice(ai, Math.max(ai, i)).filter((x) => !pairs.has(x.index)),
      b.slice(bj, Math.max(bj, j)).filter((y) => !taken.has(y.index)),
    );
    [ai, bj] = [Math.max(ai, i + 1), Math.max(bj, j + 1)];
  }
  keepCells(a, b, pairs);
  return pairs;
}
