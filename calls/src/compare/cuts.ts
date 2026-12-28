// Enter and Backspace: a line that stands in the other file as several, one behind the other, or several that stand there as
// one. That is known before lines are paired by their words, as a piece can read as another line does.
import type { Unit } from "./units.ts";

/** So many pieces at most, and so many letters at least in all of them. */
const PIECES = 4;
const LETTERS = 12;

const bare = (words: string): string => words.replace(/[\s\u0001\u0002]+/gu, "");
type Tally = ReadonlyMap<string, number>;

/** By its words, how many times more often a line of text stands in `ys` than in `xs`; those that stand there as often are not in it. */
function moreOften(xs: readonly Unit[], ys: readonly Unit[]): Tally {
  const out = new Map<string, number>();
  for (const [some, by] of [[xs, -1], [ys, 1]] as const) for (const u of some) if (u.kind === "text") out.set(u.words, (out.get(u.words) ?? 0) + by);
  for (const [words, n] of out) if (n === 0) out.delete(words);
  return out;
}

/** The lines of `wholes` that `pieces` has in pieces, each with those. `more`: by words as they stand, as `moreOften` has it; `by`: 1 where it counts for `pieces`. */
function cutIn(wholes: readonly Unit[], pieces: readonly Unit[], more: Tally, by: 1 | -1): (readonly [whole: Unit, pieces: readonly Unit[]])[] {
  // The same without the spaces, of which a cut leaves one or takes it.
  const often = new Map<string, number>();
  for (const [words, n] of more) often.set(bare(words), (often.get(bare(words)) ?? 0) + n * by);
  // A line that is there less often than it was, and one that is there more often.
  const isLess = (words: string): boolean => (more.get(words) ?? 0) * by < 0 && (often.get(bare(words)) ?? 0) < 0 && bare(words).length >= LETTERS;
  const isMore = (words: string): boolean => (more.get(words) ?? 0) * by > 0 && (often.get(bare(words)) ?? 0) > 0;
  const less = new Map<string, Unit[]>();
  for (const u of wholes) if (u.kind === "text" && isLess(u.words)) less.set(bare(u.words), [...(less.get(bare(u.words)) ?? []), u]);
  if (less.size === 0) return [];
  const starts = new Set([...less.keys()].map((text) => text.slice(0, 2)));
  const news = pieces.map((u) => u.kind === "text" && isMore(u.words));
  const out: (readonly [Unit, readonly Unit[]])[] = [];
  // By words, how many lines that stand whole came before.
  const passed = new Map<string, number>();
  for (let i = 0; i < pieces.length; i++) {
    const first = pieces[i] as Unit;
    if (first.kind !== "text") continue;
    if (isLess(first.words)) passed.set(bare(first.words), (passed.get(bare(first.words)) ?? 0) + 1);
    if (!news.slice(i, i + PIECES).includes(true)) continue;
    let text = bare(first.words);
    if (text === "" || !(starts.has(text.slice(0, 2)) || text.length < 2)) continue;
    for (let k = i + 1; k < pieces.length && k < i + PIECES; k++) {
      const next = pieces[k] as Unit;
      if (next.kind !== "text" || next.line.scope !== first.line.scope || bare(next.words) === "") break;
      text += bare(next.words);
      // Of lines that read alike, the one that a piece has its name of, or the one at their place among them.
      const alike = less.get(text) ?? [];
      const some = pieces.slice(i, k + 1);
      const whole = alike.find((w) => w.line.para !== null && some.some((u) => u.line.para === w.line.para)) ?? alike[Math.min(passed.get(text) ?? 0, alike.length - 1)];
      if (whole === undefined || !news.slice(i, k + 1).includes(true)) continue;
      less.set(text, alike.filter((w) => w !== whole));
      out.push([whole, some]);
      i = k;
      break;
    }
  }
  return out;
}

/** The pairs that cuts and joins of lines give, by the lines' places, and the other pieces, which are no line of the other file. */
export function cutsBetween(xs: readonly Unit[], ys: readonly Unit[]): { readonly told: (readonly [number, number])[]; readonly apart: ReadonlySet<Unit> } {
  const told: (readonly [number, number])[] = [];
  const apart = new Set<Unit>();
  const more = moreOften(xs, ys);
  /** The piece that kept the line's name, or the first. */
  const kept = (whole: Unit, some: readonly Unit[]): Unit => some.find((u) => u.line.para !== null && u.line.para === whole.line.para) ?? (some[0] as Unit);
  for (const [x, some] of cutIn(xs, ys, more, 1)) {
    const y = kept(x, some);
    told.push([x.at, y.at]);
    for (const u of some) if (u !== y) apart.add(u);
  }
  const taken = new Set(told.flatMap(([i]) => i));
  for (const [y, some] of cutIn(ys, xs, more, -1)) {
    if (some.some((u) => taken.has(u.at)) || apart.has(y) || told.some(([, j]) => j === y.at)) continue;
    const x = kept(y, some);
    told.push([x.at, y.at]);
    for (const u of some) if (u !== x) apart.add(u);
  }
  return { told, apart };
}
