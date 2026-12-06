import type { Entropy } from "@agentic-office/types";

/**
 * Distinct anchors for a read that drops them: the compare needs blocks addressed, not anchors that last. Two versions
 * compared with anchors on both sides count from places apart, or the compare takes them for one lineage.
 */
export function counter(from = 0): Entropy {
  let next = from;
  return {
    bytes: (n) => {
      const out = new Uint8Array(n);
      for (let i = n - 1, v = next++; i >= 0; i--, v >>>= 8) out[i] = v & 0xff;
      return out;
    },
  };
}
