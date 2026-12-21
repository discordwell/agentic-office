// Subscripts and superscripts set so far from their line's baseline that the baselines alone part them from it (a
// figure 9 pt high, 5.5 pt under words of 11 pt): their characters rejoined to the line they are drawn in.
import type { PlacedChar } from "./lines.ts";

/** A script is set at most this share of its line's size, and its baseline within this many of that size of the line's. */
const SMALLER = 0.9;
const REACH = 0.62;
/** It follows the character before it, or stands before the one after it, this close, in the line's size. */
const CLOSE = 0.2;

/** Whether `p` is a script drawn beside `by`, a character of a line: smaller, near its baseline, nothing between. */
export function scriptOf(p: PlacedChar, by: PlacedChar): boolean {
  const size = by.c.size;
  const gap = p.from >= by.from ? p.from - by.to : by.from - p.to;
  return (
    p.dir === by.dir &&
    p.invisible === by.invisible &&
    p.c.size <= SMALLER * size &&
    Math.abs(p.base - by.base) <= REACH * size &&
    gap >= -CLOSE * size &&
    gap <= CLOSE * size
  );
}

/** A group's characters as the runs its file draws them in, one after another in PDFium's order. */
function runsOf(group: readonly PlacedChar[]): PlacedChar[][] {
  const out: PlacedChar[][] = [];
  for (const p of [...group].sort((a, b) => a.i - b.i)) {
    const run = out.at(-1);
    if (run !== undefined && p.i - (run.at(-1)?.i ?? 0) <= 2) run.push(p);
    else out.push([p]);
  }
  return out;
}

/** The nearest character the file draws before or after place `i`, past the line ends PDFium puts between. */
function beside(at: ReadonlyMap<number, PlacedChar>, i: number, step: 1 | -1): PlacedChar | undefined {
  for (let k = 1; k <= 3; k++) {
    const p = at.get(i + k * step);
    if (p !== undefined) return p;
  }
  return undefined;
}

/**
 * Baseline groups with each script's run of characters in the group of the character it is drawn beside. A run is a
 * script where its first character follows a larger one, or its last stands before one, and no other character of that
 * line stands over it.
 */
export function withScripts(groups: readonly PlacedChar[][]): PlacedChar[][] {
  const at = new Map(groups.flat().map((p) => [p.i, p] as const));
  const home = new Map(groups.flatMap((g) => g.map((p) => [p, g] as const)));
  const moved = new Map<PlacedChar, PlacedChar[]>();
  for (const g of groups)
    for (const run of runsOf(g)) {
      const [first, last] = [run[0], run.at(-1)];
      if (first === undefined || last === undefined) continue;
      const [before, after] = [beside(at, first.i, -1), beside(at, last.i, 1)];
      const by = [
        ...(before !== undefined && before.from <= first.from && scriptOf(first, before) ? [before] : []),
        ...(after !== undefined && after.from >= last.from && scriptOf(last, after) ? [after] : []),
      ][0];
      const line = by === undefined ? undefined : home.get(by);
      if (line === undefined || line === g) continue;
      const clear = line.every((p) => Math.min(p.to, last.to) - Math.max(p.from, first.from) <= CLOSE * p.c.size);
      if (clear) for (const p of run) moved.set(p, line);
    }
  if (moved.size === 0) return [...groups];
  return groups
    .map((g) => [...g.filter((p) => !moved.has(p)), ...[...moved].flatMap(([p, to]) => (to === g ? [p] : []))])
    .filter((g) => g.length > 0)
    .map((g) => g.sort((a, b) => a.from - b.from));
}
