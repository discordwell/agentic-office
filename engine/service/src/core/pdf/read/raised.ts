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

/** The larger character a run follows, or stands before, in the file's order: the one it is a script of. */
function drawnBeside(at: ReadonlyMap<number, PlacedChar>, first: PlacedChar, last: PlacedChar): PlacedChar | undefined {
  const [before, after] = [beside(at, first.i, -1), beside(at, last.i, 1)];
  if (before !== undefined && before.from <= first.from && scriptOf(first, before)) return before;
  return after !== undefined && after.from >= last.from && scriptOf(last, after) ? after : undefined;
}

/** A script the file draws apart from its line is at most this wide and this far from all else at its height, in the line's size. */
const ALONE = 1.5;

/** A group's characters cut where they leave a gap wider than their size: what stands at one place of its height. */
function piecesOf(group: readonly PlacedChar[]): PlacedChar[][] {
  const out: PlacedChar[][] = [];
  for (const p of group) {
    const piece = out.at(-1);
    if (piece !== undefined && p.from - (piece.at(-1)?.to ?? 0) <= p.c.size) piece.push(p);
    else out.push([p]);
  }
  return out;
}

/**
 * The character a short piece of group `g` stands beside as a script by place alone, where the file draws the scripts
 * after the rest of the page: null for a piece as long as a caption's words, or with more at its height near it.
 */
function placedBeside(
  piece: readonly PlacedChar[],
  g: readonly PlacedChar[],
  groups: readonly PlacedChar[][],
): PlacedChar | null {
  const [first, last] = [piece[0], piece.at(-1)];
  if (first === undefined || last === undefined) return null;
  const alone = (by: PlacedChar): boolean => {
    const most = ALONE * by.c.size;
    const far = (p: PlacedChar): boolean => first.from - p.to > most || p.from - last.to > most;
    return last.to - first.from <= most && g.every((p) => piece.includes(p) || far(p));
  };
  const reads = (by: PlacedChar): boolean =>
    (by.from <= first.from && scriptOf(first, by)) || (by.from >= last.from && scriptOf(last, by));
  for (const o of groups) {
    const by = o === g ? undefined : o.find((p) => reads(p) && alone(p));
    if (by !== undefined) return by;
  }
  return null;
}

/** Whether no character of `line` stands over or under the run from `first` to `last`. */
const clear = (line: readonly PlacedChar[], first: PlacedChar, last: PlacedChar): boolean =>
  line.every((p) => Math.min(p.to, last.to) - Math.max(p.from, first.from) <= CLOSE * p.c.size);

/**
 * Baseline groups with each script's characters in the group of the character they are drawn beside. A run is a script
 * where its first character follows a larger one, or its last stands before one, in the file's order or, drawn apart
 * from its line, by its place, and no other character of that line stands over it.
 */
export function withScripts(groups: readonly PlacedChar[][]): PlacedChar[][] {
  const at = new Map(groups.flat().map((p) => [p.i, p] as const));
  const home = new Map(groups.flatMap((g) => g.map((p) => [p, g] as const)));
  const most = groups.flat().reduce((size, p) => Math.max(size, p.c.size), 0);
  const moved = new Map<PlacedChar, PlacedChar[]>();
  const move = (run: readonly PlacedChar[], g: readonly PlacedChar[], by: PlacedChar | null | undefined): void => {
    const [first, last, line] = [run[0], run.at(-1), by == null ? undefined : home.get(by)];
    if (first === undefined || last === undefined || line === undefined || line === g) return;
    if (clear(line, first, last)) for (const p of run) moved.set(p, line);
  };
  for (const g of groups) {
    for (const run of runsOf(g)) {
      const [first, last] = [run[0], run.at(-1)];
      if (first !== undefined && last !== undefined) move(run, g, drawnBeside(at, first, last));
    }
    for (const piece of piecesOf(g.filter((p) => !moved.has(p)))) {
      const wide = (piece.at(-1)?.to ?? 0) - (piece[0]?.from ?? 0);
      if (wide <= ALONE * most && (piece[0]?.c.size ?? 0) <= SMALLER * most) move(piece, g, placedBeside(piece, g, groups));
    }
  }
  if (moved.size === 0) return [...groups];
  return groups
    .map((g) => [...g.filter((p) => !moved.has(p)), ...[...moved].flatMap(([p, to]) => (to === g ? [p] : []))])
    .filter((g) => g.length > 0)
    .map((g) => g.sort((a, b) => a.from - b.from));
}
