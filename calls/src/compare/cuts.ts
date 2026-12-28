// Enter and Backspace: a line that stands in the other file as several, one behind the other, or several that stand there as
// one. That is known before lines are paired by their words, as a piece can read as another line does.
import type { Unit } from "./units.ts";

/** So many pieces at most, and so many letters at least in all of them. */
const PIECES = 4;
const LETTERS = 12;

const bare = (u: Unit): string => u.words.replace(/[\s\u0001\u0002]+/gu, "");
function countOf(some: readonly Unit[]): Map<string, number> {
  const out = new Map<string, number>();
  for (const u of some) if (u.kind === "text") out.set(bare(u), (out.get(bare(u)) ?? 0) + 1);
  return out;
}

/** The lines of `wholes` that `pieces` has in pieces, each with those. */
function cutIn(wholes: readonly Unit[], pieces: readonly Unit[]): (readonly [whole: Unit, pieces: readonly Unit[]])[] {
  const [had, has] = [countOf(wholes), countOf(pieces)];
  // A line that is there less often than it was, and one that is there more often.
  const less = new Map<string, Unit[]>();
  for (const u of wholes) {
    const text = bare(u);
    if (u.kind === "text" && text.length >= LETTERS) less.set(text, [...(less.get(text) ?? []), u]);
  }
  const more = (u: Unit): boolean => (has.get(bare(u)) ?? 0) > (had.get(bare(u)) ?? 0);
  const starts = new Set([...less.keys()].map((text) => text.slice(0, 2)));
  const out: (readonly [Unit, readonly Unit[]])[] = [];
  // By words, how many lines that stand whole came before.
  const passed = new Map<string, number>();
  for (let i = 0; i < pieces.length; i++) {
    const first = pieces[i] as Unit;
    if (less.has(bare(first))) passed.set(bare(first), (passed.get(bare(first)) ?? 0) + 1);
    if (first.kind !== "text" || bare(first) === "" || !(starts.has(bare(first).slice(0, 2)) || bare(first).length < 2)) continue;
    let text = bare(first);
    for (let k = i + 1; k < pieces.length && k < i + PIECES; k++) {
      const next = pieces[k] as Unit;
      if (next.kind !== "text" || next.line.scope !== first.line.scope || bare(next) === "") break;
      text += bare(next);
      const some = pieces.slice(i, k + 1);
      // Of lines that read alike, the one that a piece has its name of, or the one at their place among them.
      const alike = less.get(text) ?? [];
      const whole = alike.find((w) => w.line.para !== null && some.some((u) => u.line.para === w.line.para)) ?? alike[Math.min(passed.get(text) ?? 0, alike.length - 1)];
      if (whole === undefined || !some.some(more)) continue;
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
