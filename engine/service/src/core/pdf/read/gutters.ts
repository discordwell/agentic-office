// The white strip between two columns of text set close together. Lines of both often share a baseline, and a gap
// narrower than most that part two lines (lines.ts) is all that is between them: LaTeX's columns stand 10 pt apart.
// It is no gap between words where line after line leaves the same strip empty with many letters on both sides of it.
import type { PlacedChar } from "./lines.ts";

export interface Gutter {
  readonly from: number;
  readonly to: number;
  /** The first and the last baseline it parts. */
  readonly first: number;
  readonly last: number;
}

interface Strip extends Gutter {
  /** How many baselines it parts, and how many lines of one column alone end at it or start at it. */
  readonly parted: number;
  readonly beside: number;
  /** The letters of those lines left of it, and right of it. */
  readonly letters: readonly [readonly number[], readonly number[]];
  /** The last baseline that leaves it empty. */
  readonly seen: number;
}

/**
 * The least width in type sizes; the least proof, two for a baseline it parts and one for a line of one column that
 * runs up to it, as the lines under a short last column do; and the letters of most of them on each side.
 */
const WIDTH = 0.8;
const PROOF = 8;
const LETTERS = 12;
/** Baselines further apart than this many type sizes are no lines of one text. */
const APART = 4;

const median = (xs: readonly number[]): number => [...xs].sort((a, b) => a - b)[Math.floor(xs.length / 2)] ?? 0;

/** The strips a baseline leaves empty, the page's left and right of its words included. `group`: in order along it. */
function whites(group: readonly PlacedChar[]): { from: number; to: number }[] {
  const out: { from: number; to: number }[] = [];
  let reach = -Infinity;
  for (const p of group) {
    if (p.from > reach) out.push({ from: reach, to: p.from });
    reach = Math.max(reach, p.to);
  }
  return [...out, { from: reach, to: Infinity }];
}

/** One baseline: its characters in order along it, where it stands, their type size and the strips it leaves empty. */
interface Baseline {
  readonly group: readonly PlacedChar[];
  readonly base: number;
  readonly size: number;
  readonly whites: readonly { readonly from: number; readonly to: number }[];
}

const baselineOf = (group: readonly PlacedChar[]): Baseline => ({
  group,
  base: median(group.map((p) => p.base)),
  size: median(group.map((p) => p.c.size)),
  whites: whites(group),
});

/** What is left of a strip once a baseline's words stand in it; null where too little is. */
function goneOn(strip: Strip, { group, base, size, whites }: Baseline): Strip | null {
  const left = whites
    .map((w) => ({ from: Math.max(w.from, strip.from), to: Math.min(w.to, strip.to) }))
    .filter((w) => w.to - w.from >= WIDTH * size)
    .sort((a, b) => b.to - b.from - (a.to - a.from))[0];
  if (left === undefined || base - strip.seen > APART * size) return null;
  const before = group.filter((p) => p.to <= left.from + 0.1).length;
  const on = { ...strip, ...left, seen: base };
  const near = before === 0 ? (group[0]?.from ?? Infinity) - strip.to : strip.from - Math.max(...group.map((p) => p.to));
  const both = before > 0 && before < group.length;
  if (!both && near > 1.5 * size) return on;
  const [more, less] = strip.letters;
  const letters = [before > 0 ? [...more, before] : more, before < group.length ? [...less, group.length - before] : less] as const;
  return both ? { ...on, last: base, parted: strip.parted + 1, letters } : { ...on, beside: strip.beside + 1, letters };
}

const parts = (s: Strip): boolean =>
  s.parted > 0 && 2 * s.parted + s.beside >= PROOF && s.letters.every((n) => median(n) >= LETTERS);

/** The gutters between a page's columns. `groups`: its baselines' characters, each in order along its line. */
export function guttersOf(groups: readonly (readonly PlacedChar[])[]): Gutter[] {
  const flat = groups
    .filter((g) => g[0]?.dir === 0)
    .map(baselineOf)
    .sort((a, b) => a.base - b.base);
  const out: Strip[] = [];
  let open: Strip[] = [];
  for (const line of flat) {
    const { base, size } = line;
    const gone = open.map((s) => ({ s, on: goneOn(s, line) }));
    const next = gone.flatMap(({ on }) => on ?? []);
    out.push(...gone.flatMap(({ s, on }) => (on === null ? [s] : [])));
    const fresh = line.whites.filter(
      (w) => Number.isFinite(w.from) && Number.isFinite(w.to) && w.to - w.from >= WIDTH * size && !next.some((s) => s.from < w.to && s.to > w.from),
    );
    const begun = fresh.flatMap((w) => goneOn({ ...w, first: base, last: base, seen: base, parted: 0, beside: 0, letters: [[], []] }, line) ?? []);
    open = [...next, ...begun];
  }
  return [...out, ...open].filter(parts);
}
