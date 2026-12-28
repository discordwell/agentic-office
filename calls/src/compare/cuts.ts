// Enter and Backspace: a line that stands in the other file as several, one behind the other, or several that stand there as
// one. That is known before lines are paired by their words, as a piece can read as another line does.
import type { Unit } from "./units.ts";

/** So many pieces at most, and so many letters at least in all of them. */
const PIECES = 4;
const LETTERS = 12;
/** So many neighbours to each side say which of several lines that read alike it is. */
const NEAR = 4;

const bare = (words: string): string => words.replace(/[\s\u0001\u0002]+/gu, "");
type Tally = ReadonlyMap<string, number>;

/** By its words, how many times more often a line of text stands in `ys` than in `xs`; those that stand there as often are not in it. */
function moreOften(xs: readonly Unit[], ys: readonly Unit[]): Tally {
  const out = new Map<string, number>();
  for (const [some, by] of [[xs, -1], [ys, 1]] as const) for (const u of some) if (u.kind === "text") out.set(u.words, (out.get(u.words) ?? 0) + by);
  for (const [words, n] of out) if (n === 0) out.delete(words);
  return out;
}

type Cut = readonly [whole: Unit, pieces: readonly Unit[]];

/** The lines of `wholes` that `pieces` has in pieces, each with those. `more`: by words as they stand, as `moreOften` has it; `by`: 1 where it counts for `pieces`. */
function cutIn(wholes: readonly Unit[], pieces: readonly Unit[], more: Tally, by: 1 | -1): Cut[] {
  // The same without the spaces, of which a cut leaves one or takes it.
  const often = new Map<string, number>();
  for (const [words, n] of more) often.set(bare(words), (often.get(bare(words)) ?? 0) + n * by);
  // A line that is there less often than it was, and one that is there more often.
  const isLess = (words: string): boolean => (more.get(words) ?? 0) * by < 0 && (often.get(bare(words)) ?? 0) < 0 && bare(words).length >= LETTERS;
  const isMore = (words: string): boolean => (more.get(words) ?? 0) * by > 0 && (often.get(bare(words)) ?? 0) > 0;
  const less = new Map<string, Unit[]>();
  for (const u of wholes) {
    if (u.kind !== "text" || !isLess(u.words)) continue;
    const some = less.get(bare(u.words));
    if (some === undefined) less.set(bare(u.words), [u]);
    else some.push(u);
  }
  if (less.size === 0) return [];
  const starts = new Set([...less.keys()].map((text) => text.slice(0, 2)));
  const news = pieces.map((u) => u.kind === "text" && isMore(u.words));
  const found: { readonly cut: Cut; readonly text: string; readonly score: number }[] = [];
  pieces.forEach((first, i) => {
    if (first.kind !== "text" || !news.slice(i, i + PIECES).includes(true)) return;
    let text = bare(first.words);
    if (text === "" || !(starts.has(text.slice(0, 2)) || text.length < 2)) return;
    for (let k = i + 1; k < pieces.length && k < i + PIECES; k++) {
      const next = pieces[k] as Unit;
      if (next.kind !== "text" || next.line.scope !== first.line.scope || bare(next.words) === "") break;
      text += bare(next.words);
      if (news.slice(i, k + 1).includes(true))
        for (const whole of less.get(text) ?? []) found.push({ cut: [whole, pieces.slice(i, k + 1)], text, score: fits(wholes, whole, pieces, i, k) });
    }
  });
  const taken = new Set<Unit>();
  const out: Cut[] = [];
  // Of lines that read alike it is the one with the name, or between the neighbours, that the pieces have; and no more
  // of them were cut than are there less often.
  for (const { cut, text } of found.sort((p, q) => q.score - p.score)) {
    const all = [cut[0], ...cut[1]];
    if ((often.get(text) ?? 0) >= 0 || all.some((u) => taken.has(u))) continue;
    often.set(text, (often.get(text) ?? 0) + 1);
    for (const u of all) taken.add(u);
    out.push(cut);
  }
  return out;
}

/** How well a line stands where pieces [i, k] do in the other file: by its name, by its neighbours, by its place. */
function fits(wholes: readonly Unit[], whole: Unit, pieces: readonly Unit[], i: number, k: number): number {
  const named = (x: Unit, y: Unit): boolean => x.line.para !== null && x.line.para === y.line.para;
  let score = pieces.slice(i, k + 1).some((u) => named(whole, u)) ? 1000 : 0;
  for (const by of [1, -1])
    for (let d = 1; d <= NEAR; d++) {
      const [x, y] = [wholes[whole.at + by * d], pieces[(by > 0 ? k : i) + by * d]];
      if (x === undefined && y === undefined) score += 2 * (NEAR + 1 - d);
      if (x === undefined || y === undefined || !(named(x, y) || x.words === y.words)) break;
      score += (named(x, y) ? 3 : 2) * (NEAR + 1 - d);
    }
  return score - Math.abs(whole.at - i) / 1000;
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
