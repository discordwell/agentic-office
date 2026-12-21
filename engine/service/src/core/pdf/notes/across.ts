// The free stretches across a band of a page: what a printed note's room is made of, beside a line and inside a room.
import type { Rect } from "@agentic-office/types";

/** The stretches of `band` from its left to its right that nothing of `ink` reaches into, left to right. */
export function freeAcross(ink: readonly Rect[], band: Rect): (readonly [number, number])[] {
  const cuts = ink
    .filter((r) => r.top < band.bottom - 0.01 && r.bottom > band.top + 0.01)
    .map((r) => [r.x0, r.x1] as const)
    .sort((a, b) => a[0] - b[0]);
  const out: (readonly [number, number])[] = [];
  let at = band.x0;
  for (const [a, b] of [...cuts, [band.x1, band.x1] as const]) {
    const to = Math.min(a, band.x1);
    if (to > at) out.push([at, to]);
    at = Math.max(at, b);
  }
  return out;
}
