// The item lines of a sequence: which lines are items, at what level, the document's block each stands for, and which
// stand one under the other.
import type { ProjectedBlock } from "@agentic-office/contracts";
import type { Entry } from "./seq.ts";

/** The block a line stands for: its base, or with `moved` a moved line's own block, whose list a new item joins too. */
export const blockOf = (e: Entry | undefined, moved: boolean): ProjectedBlock | undefined =>
  e?.base?.block ?? (moved ? e?.from?.block : undefined);

export const isItemLine = (e: Entry | undefined): boolean =>
  e?.line.kind === "block" && e.line.marker?.m === "item";

/** An item line's level, from 1; 0 for any other line. */
export const levelOf = (e: Entry | undefined): number =>
  e?.line.kind === "block" && e.line.marker?.m === "item" ? e.line.marker.level : 0;

/** Whether line `k` shows an object that the paragraph over it holds, as a text box: in the file nothing parts the two. */
function isHeld(seq: readonly Entry[], k: number): boolean {
  const own = seq[k]?.base?.block;
  if (own?.kind !== "opaque") return false;
  const holder = seq.slice(0, k).findLast((e) => blockOf(e, true)?.kind !== "opaque");
  const over = blockOf(holder, true);
  return over !== undefined && over.scope === own.scope && over.ordinal === own.ordinal;
}

/** The line over (-1) or under (1) line `k`, the lines of objects that a paragraph holds passed over. */
export function beside(seq: readonly Entry[], k: number, step: 1 | -1): number {
  let at = k + step;
  while (isHeld(seq, at)) at += step;
  return at;
}

/** Entries' indexes from `index` outward: one direction, then the other. */
export function* outward(length: number, index: number, below: boolean): Generator<number> {
  const down = [...Array(Math.max(0, length - index - 1)).keys()].map((k) => index + 1 + k);
  const up = [...Array(index).keys()].map((k) => index - 1 - k);
  yield* below ? [...down, ...up] : [...up, ...down];
}

/** The first and the last line of the run around `index` whose lines `holds` is true of, held objects passed over. */
export function runOf(
  seq: readonly Entry[],
  index: number,
  holds: (k: number) => boolean,
): readonly [number, number] {
  const last = (step: 1 | -1): number => {
    let at = index;
    for (let k = beside(seq, at, step); holds(k); k = beside(seq, k, step)) at = k;
    return at;
  };
  return [last(-1), last(1)];
}

/** The item line of `level` just above `index` in its run of item lines, deeper ones passed over; null for none. */
export function itemAbove(seq: readonly Entry[], index: number, level: number): number | null {
  for (let k = beside(seq, index, -1); isItemLine(seq[k]); k = beside(seq, k, -1)) {
    const at = levelOf(seq[k]);
    if (at < level) return null;
    if (at === level) return k;
  }
  return null;
}
