// The one seeded source of the core's generated tests: the same seed draws the same numbers and bytes.
// fast-check is not a dependency of this package, so its properties draw from here.
import type { Entropy } from "@agentic-office/types";

/** Numbers in [0, 1) from a 32-bit seed (mulberry32). */
export function random(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = Math.imul(a ^ (a >>> 15), a | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

export function entropy(seed: number): Entropy {
  const r = random(seed);
  return { bytes: (n) => Uint8Array.from({ length: n }, () => Math.floor(r() * 256)) };
}

/** One of `items`, by weight when weights are given. */
export function pick<T>(r: () => number, items: readonly T[], weights?: readonly number[]): T {
  const w = weights ?? items.map(() => 1);
  let x = r() * w.reduce((a, b) => a + b, 0);
  for (const [i, item] of items.entries()) {
    x -= w[i] ?? 0;
    if (x < 0) return item;
  }
  const last = items.at(-1);
  if (last === undefined) throw new RangeError("pick from no items");
  return last;
}
