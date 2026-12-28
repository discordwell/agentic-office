// Enter and Backspace: a line that stands in the other version as several, one behind the other, or several that are one
// there. That is known before lines are paired by their words, as a piece can read like another line.

/** Lines of the one version and what they are in the other: one line on one side, its pieces on the other. */
export interface Cut {
  readonly a: readonly number[];
  readonly b: readonly number[];
}

/** So many pieces at most. */
const PIECES = 4;
/** A half that was written in after the cut has more than this of the words it had. */
const STILL = 0.6;

const bare = (text: string): string => text.replace(/\s+/gu, "");
const wordsIn = (text: string): string[] => text.split(/\s+/u).filter((w) => w !== "");

/** By what lines read, how many times more often the first version has them. */
function moreOften(xs: readonly string[], ys: readonly string[]): ReadonlyMap<string, number> {
  const out = new Map<string, number>();
  for (const [some, by] of [[xs, 1], [ys, -1]] as const) for (const x of some) if (bare(x) !== "") out.set(bare(x), (out.get(bare(x)) ?? 0) + by);
  return new Map([...out].filter(([, n]) => n > 0));
}

const isStill = (was: readonly string[], is: readonly string[]): boolean => {
  const left = [...was];
  const common = is.filter((w) => left.includes(w) && left.splice(left.indexOf(w), 1).length > 0).length;
  return common > 1 && common > Math.max(was.length, is.length) * STILL;
};
/** Whether two lines are the halves of one, one of them or both written in since. */
function areHalves(whole: string, first: string, second: string): boolean {
  const [all, head, tail] = [wordsIn(whole), wordsIn(first), wordsIn(second)];
  const begins = head.length > 0 && head.length < all.length && head.every((w, k) => w === all[k]);
  const ends = tail.length > 0 && tail.length < all.length && tail.every((w, k) => w === all[all.length - tail.length + k]);
  if ((begins && isStill(all.slice(head.length), tail)) || (ends && isStill(all.slice(0, all.length - tail.length), head))) return true;
  return all.some((_, k) => isStill(all.slice(0, k), head) && isStill(all.slice(k), tail));
}

function piecesOf(wholes: readonly string[], pieces: readonly string[]): { readonly whole: number; readonly pieces: readonly number[] }[] {
  const [less, more] = [new Map(moreOften(wholes, pieces)), moreOften(pieces, wholes)];
  const out: { whole: number; pieces: number[] }[] = [];
  if (less.size === 0 || more.size === 0) return out;
  const [reads, there] = [wholes.map(bare), pieces.map(bare)];
  const [cut, taken] = [new Set<number>(), new Set<number>()];
  const isLess = (text: string): boolean => (less.get(text) ?? 0) > 0;
  const isPiece = (j: number): boolean => j < pieces.length && there[j] !== "" && !taken.has(j);
  /** Runs of lines that read as `text`, a whole one: each [from, to) is one by the lines before and after both. */
  const takeAll = (runs: readonly { readonly text: string; readonly from: number; readonly to: number }[]): void => {
    for (;;) {
      const extra = (isBefore: (at: number) => boolean): number => out.reduce((n, c) => n + (isBefore(c.pieces[0] ?? 0) ? c.pieces.length - 1 : 0), 0);
      const [best] = runs
        .filter((r) => isLess(r.text) && Array.from({ length: r.to - r.from }, (_, k) => r.from + k).every(isPiece))
        .flatMap(({ text, from, to }) => {
          const [before, after] = [from - extra((at) => at < from), pieces.length - to - extra((at) => at >= to)];
          const alike = reads.flatMap((t, i) => (t === text ? [i] : []));
          // Where lines came or went before it, it is the one that as many like it stand before.
          const passed = there.slice(0, from).filter((t) => t === text).length + out.filter((c) => reads[c.whole] === text && (c.pieces[0] ?? 0) < from).length;
          return alike.flatMap((whole, n) => (cut.has(whole) ? [] : [{ text, from, to, whole, away: Math.abs(whole - before) + Math.abs(wholes.length - 1 - whole - after), off: Math.abs(n - passed) }]));
        })
        .sort((x, y) => x.away - y.away || x.off - y.off || x.from - y.from);
      if (best === undefined) return;
      const some = Array.from({ length: best.to - best.from }, (_, k) => best.from + k);
      for (const j of some) taken.add(j);
      cut.add(best.whole);
      less.set(best.text, (less.get(best.text) ?? 1) - 1);
      out.push({ whole: best.whole, pieces: some });
    }
  };
  takeAll(
    there.flatMap((_, from) => {
      const runs: { text: string; from: number; to: number }[] = [];
      for (let [to, text] = [from, ""]; isPiece(to) && to - from < PIECES; to++) {
        text += there[to];
        // Lines that the other version has as well are no pieces of another.
        if (to > from && isLess(text) && there.slice(from, to + 1).some((t) => more.has(t))) runs.push({ text, from, to: to + 1 });
      }
      return runs;
    }),
  );
  if ([...less.values()].every((n) => n <= 0)) return out;
  takeAll(
    there.flatMap((_, j) => {
      if (!isPiece(j) || !isPiece(j + 1) || !more.has(there[j] ?? "") || !more.has(there[j + 1] ?? "")) return [];
      return [...less.keys()].filter((text) => isLess(text) && areHalves(wholes[reads.indexOf(text)] ?? "", pieces[j] ?? "", pieces[j + 1] ?? "")).map((text) => ({ text, from: j, to: j + 2 }));
    }),
  );
  return out;
}

export function cutsBetween(xs: readonly string[], ys: readonly string[]): Cut[] {
  const cuts = piecesOf(xs, ys).map((c): Cut => ({ a: [c.whole], b: c.pieces }));
  const [as, bs] = [new Set(cuts.flatMap((c) => c.a)), new Set(cuts.flatMap((c) => c.b))];
  const joins = piecesOf(ys, xs).map((c): Cut => ({ a: c.pieces, b: [c.whole] }));
  return [...cuts, ...joins.filter((c) => !c.a.some((i) => as.has(i)) && !c.b.some((j) => bs.has(j)))];
}
