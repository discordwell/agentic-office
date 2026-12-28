// Which of like words a deletion strikes (diff.ts). Of "a key and a spare for" typed as "a key for" the words struck
// are " and a spare" or "and a spare ": the text alone cannot tell, and beside another person's pending insertion it
// matters. Where one of the two is what they put in, that one is struck, so that rejecting theirs and accepting this
// one, or the other way round, leaves the spaces the text had.
import type { Token } from "./diff.ts";
import type { Layout, Segment } from "./layout.ts";

type Pair = [number, number];

/** How ill words from..to of the document are struck together: 0 is best (insertionsFit). */
export type Struck = (from: number, to: number) => number;

const insertedBy = (s: Segment): string | null | undefined =>
  (s.k === "text" || s.k === "char" ? s.leaf.revs : s.revs).find(
    (r) => r.kind === "ins" || r.kind === "moveTo",
  )?.author;

/**
 * 0 for the whole of what one author has put in at a place, 2 for a part of it with words beside it that are not,
 * 1 for anything else; null where nothing is pending as put in.
 */
export function insertionsFit(layout: Layout): Struck | null {
  const spans: { from: number; to: number; readonly by: string | null }[] = [];
  for (const s of layout.segments) {
    const by = insertedBy(s);
    if (s.to === s.from || by === undefined) continue;
    const last = spans.at(-1);
    if (last?.to === s.from && last.by === by) last.to = s.to;
    else spans.push({ from: s.from, to: s.to, by });
  }
  if (spans.length === 0) return null;
  return (from, to) => {
    if (spans.some((s) => s.from === from && s.to === to)) return 0;
    const torn = spans.some(
      (s) =>
        s.from < to &&
        from < s.to &&
        !(from <= s.from && s.to <= to) &&
        !(s.from <= from && to <= s.to),
    );
    return torn ? 2 : 1;
  };
}

/**
 * The pairs with each run of words the replacement only takes out put, among the places that give the same text,
 * where it is struck best, the nearest of like ones. `whole`: whether pairs keep only whole words.
 */
export function deletedFitted(
  pairs: readonly Pair[],
  a: readonly Token[],
  b: readonly Token[],
  base: number,
  struck: Struck,
  whole: (pairs: readonly Pair[]) => boolean,
): readonly Pair[] {
  const at = (x: number, out: readonly Pair[]): Pair =>
    x < 0 ? [-1, -1] : (out[x] ?? [a.length, b.length]);
  const endOf = (i: number): number => (a[i]?.at ?? 0) + (a[i]?.text.length ?? 0);
  let out = pairs;
  for (let k = 0; k <= pairs.length; k++) {
    const [[pi, pj], [ni, nj]] = [at(k - 1, out), at(k, out)];
    const gone = ni - pi - 1;
    if (gone <= 0) continue;
    if (nj !== pj + 1) {
      // Typed anew as well: the word kept on either side is the one past what they put in, where one there is like it.
      const past = (kept: number, ways: number, all: (s: number) => boolean): readonly Pair[] | null => {
        const [i, j] = at(kept, out);
        const [ui, uj] = at(kept + ways, out);
        if (ui !== i + ways || uj !== j + ways) return null;
        const s = Array.from({ length: gone }, (_, x) => pi + 1 + x).find((x) => a[x]?.text === a[i]?.text && all(x));
        const moved = s === undefined ? out : out.map((p, y): Pair => (y === kept ? [s, j] : p));
        return s !== undefined && whole(moved) ? moved : null;
      };
      const from = (i: number): number => base + (a[i]?.at ?? 0);
      out =
        (k > 0 ? past(k - 1, -1, (s) => struck(from(pi), base + endOf(s - 1)) === 0) : null) ??
        (k < out.length ? past(k, 1, (s) => struck(from(s + 1), base + endOf(ni)) === 0) : null) ??
        out;
      continue;
    }
    const rank = (by: number): number =>
      struck(base + (a[pi + 1 + by]?.at ?? 0), base + endOf(ni - 1 + by));
    let [best, least] = [out, rank(0)];
    /** The pairs with the run `t` places back (`way` -1) or on (1), or null where other text or a change stands. */
    const slide = (way: 1 | -1, t: number): readonly Pair[] | null => {
      const x = way < 0 ? k - t : k + t - 1;
      const [i, j] = out[x] ?? [-1, -1];
      const next = way < 0 ? [pi + 1 - t, pj + 1 - t] : [ni + t - 1, nj + t - 1];
      if (i < 0 || i !== next[0] || j !== next[1]) return null;
      if (a[i]?.text !== a[i - way * gone]?.text) return null;
      return out.map(([u, v], y): Pair => {
        if (way < 0) return y < k && y >= k - t ? [u + gone, v] : [u, v];
        return y >= k && y < k + t ? [u - gone, v] : [u, v];
      });
    };
    // Beside another change it would be one with that.
    const alone = (by: number): boolean => {
      const [i, j] = at(by < 0 ? k - 1 + by : k + by, out);
      return by < 0 ? i === pi + by && j === pj + by : i === ni + by && j === nj + by;
    };
    const open = new Set<1 | -1>([-1, 1]);
    for (let t = 1; least > 0 && open.size > 0; t++)
      for (const way of [...open]) {
        const slid = slide(way, t);
        if (slid === null) open.delete(way);
        else if (rank(way * t) < least && alone(way * t) && whole(slid))
          [best, least] = [slid, rank(way * t)];
      }
    out = best;
  }
  return out;
}
