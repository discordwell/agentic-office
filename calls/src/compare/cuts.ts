// Enter and Backspace: a line that stands in the other file as several, one behind the other, or several that stand there as
// one. That is known before lines are paired by their words, as a piece can read as another line does.
import type { Unit } from "./units.ts";

/** So many pieces at most, and so many letters at least in all of them. */
const PIECES = 4;
const LETTERS = 12;
/** So many neighbours to each side say which of several lines that read alike it is. */
const NEAR = 4;

const bare = (u: Unit): string => u.words.replace(/[\s\u0001\u0002]+/gu, "");
function countOf(some: readonly Unit[]): Map<string, number> {
  const out = new Map<string, number>();
  for (const u of some) if (u.kind === "text") out.set(bare(u), (out.get(bare(u)) ?? 0) + 1);
  return out;
}

type Cut = readonly [whole: Unit, pieces: readonly Unit[]];

/** The lines of `wholes` that `pieces` has in pieces, each with those. */
function cutIn(wholes: readonly Unit[], pieces: readonly Unit[]): Cut[] {
  const [had, has] = [countOf(wholes), countOf(pieces)];
  // Only a line that is there less often than it was can have been cut, and only so many of them.
  const left = new Map<string, number>();
  const by = new Map<string, Unit[]>();
  for (const u of wholes) {
    const text = bare(u);
    const less = (had.get(text) ?? 0) - (has.get(text) ?? 0);
    if (u.kind !== "text" || text.length < LETTERS || less <= 0) continue;
    left.set(text, less);
    const some = by.get(text);
    if (some === undefined) by.set(text, [u]);
    else some.push(u);
  }
  if (by.size === 0) return [];
  const more = (u: Unit): boolean => (has.get(bare(u)) ?? 0) > (had.get(bare(u)) ?? 0);
  const starts = new Set([...by.keys()].map((text) => text.slice(0, 2)));
  const found: { readonly cut: Cut; readonly text: string; readonly score: number }[] = [];
  pieces.forEach((first, i) => {
    let text = bare(first);
    if (first.kind !== "text" || text === "" || !(text.length < 2 || starts.has(text.slice(0, 2)))) return;
    for (let k = i + 1; k < pieces.length && k < i + PIECES; k++) {
      const next = pieces[k] as Unit;
      if (next.kind !== "text" || next.line.scope !== first.line.scope || bare(next) === "") break;
      text += bare(next);
      const some = pieces.slice(i, k + 1);
      if (some.some(more)) for (const whole of by.get(text) ?? []) found.push({ cut: [whole, some], text, score: fits(wholes, whole, pieces, i, k) });
    }
  });
  const taken = new Set<Unit>();
  const out: Cut[] = [];
  // Of lines that read alike it is the one with the name, or between the neighbours, that the pieces have.
  for (const { cut, text } of found.sort((p, q) => q.score - p.score)) {
    const all = [cut[0], ...cut[1]];
    if ((left.get(text) ?? 0) <= 0 || all.some((u) => taken.has(u))) continue;
    left.set(text, (left.get(text) ?? 0) - 1);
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
  /** The piece that kept the line's name, or the first. */
  const kept = (whole: Unit, some: readonly Unit[]): Unit => some.find((u) => u.line.para !== null && u.line.para === whole.line.para) ?? (some[0] as Unit);
  for (const [x, some] of cutIn(xs, ys)) {
    const y = kept(x, some);
    told.push([x.at, y.at]);
    for (const u of some) if (u !== y) apart.add(u);
  }
  const taken = new Set(told.flatMap(([i]) => i));
  for (const [y, some] of cutIn(ys, xs)) {
    if (some.some((u) => taken.has(u.at)) || apart.has(y) || told.some(([, j]) => j === y.at)) continue;
    const x = kept(y, some);
    told.push([x.at, y.at]);
    for (const u of some) if (u !== x) apart.add(u);
  }
  return { told, apart };
}
