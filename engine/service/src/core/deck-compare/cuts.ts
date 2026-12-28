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
/** So much longer at most two halves are together, both written in. */
const MORE = 1.3;
/** Two lines with fewer of a line's words between them are looked at no further. */
const SHARED = 0.4;

const bare = (text: string): string => text.replace(/\s+/gu, "");
/** What stays of a line when it is cut: its letters and figures, as a comma or a full stop there goes or comes with it. */
const letters = (text: string): string => text.replace(/[^\p{L}\p{N}]+/gu, "") || bare(text);
const wordsIn = (text: string): string[] => text.split(/\s+/u).filter((w) => w !== "");

/** By what lines read, how many times more often the first version has them. */
function moreOften(xs: readonly string[], ys: readonly string[]): ReadonlyMap<string, number> {
  const out = new Map<string, number>();
  for (const [some, by] of [[xs, 1], [ys, -1]] as const) for (const x of some) if (bare(x) !== "") out.set(bare(x), (out.get(bare(x)) ?? 0) + by);
  return new Map([...out].filter(([, n]) => n > 0));
}

const isStill = (was: readonly string[], is: readonly string[]): boolean => {
  const left = was.map(letters);
  const common = is.map(letters).filter((w) => left.includes(w) && left.splice(left.indexOf(w), 1).length > 0).length;
  return common > 1 && common > Math.max(was.length, is.length) * STILL;
};
/** Whether two lines are the halves of one, one of them or both written in since. */
function areHalves(whole: string, first: string, second: string): boolean {
  const [all, head, tail] = [wordsIn(whole), wordsIn(first), wordsIn(second)];
  const [said, l1, l2] = [letters(whole), letters(first), letters(second)];
  const begins = l1.length > 0 && l1.length < said.length && said.startsWith(l1);
  const ends = l2.length > 0 && l2.length < said.length && said.endsWith(l2);
  /** The line at its `n`-th letter, which may lie within a word. */
  const cutAt = (n: number): readonly [string[], string[]] => {
    let [at, passed] = [0, 0];
    while (at < whole.length && passed < n) passed += /[\p{L}\p{N}]/u.test(whole[at++] ?? "") ? 1 : 0;
    // A colon or a full stop stays with the word before it.
    while (/[^\p{L}\p{N}\s]/u.test(whole[at] ?? "")) at++;
    return [wordsIn(whole.slice(0, at)), wordsIn(whole.slice(at))];
  };
  /** Whether `is` has all of `was`, with new words before or behind it. */
  const holds = (is: readonly string[], was: readonly string[]): boolean => is.length > was.length && [0, is.length - was.length].some((from) => was.every((w, k) => letters(w) === letters(is[from + k] ?? "")));
  const [rest, front] = [cutAt(l1.length)[1], cutAt(said.length - l2.length)[0]];
  if ((begins && (isStill(rest, tail) || holds(tail, rest))) || (ends && (isStill(front, head) || holds(head, front)))) return true;
  // Two lines that have a good deal more words than the one are no halves of it, but it and another like its beginning.
  return head.length + tail.length <= all.length * MORE && all.some((_, k) => isStill(all.slice(0, k), head) && isStill(all.slice(k), tail));
}

/** `became`: what lines of the older version read in the other one, which they may do here: a whole one, or a piece. */
function piecesOf(wholes: readonly string[], pieces: readonly string[], became: ReadonlyMap<string, string>): { readonly whole: number; readonly pieces: readonly number[] }[] {
  const [less, more] = [new Map(moreOften(wholes, pieces)), moreOften(pieces, wholes)];
  const out: { whole: number; pieces: number[] }[] = [];
  if (less.size === 0 || more.size === 0) return out;
  const [reads, there] = [wholes.map(bare), pieces.map(bare)];
  const [cut, taken] = [new Set<number>(), new Set<number>()];
  const isLess = (text: string): boolean => (less.get(text) ?? 0) > 0;
  const isFree = (j: number): boolean => j < pieces.length && !taken.has(j);
  const isPiece = (j: number): boolean => isFree(j) && there[j] !== "";
  // An empty line between two pieces came with the cut, where the other version has none more.
  const empty = (some: readonly string[]): number => some.filter((x) => x === "").length;
  const isSpaced = empty(there) > empty(reads);
  /** Runs of lines that read as `text`, a whole one: each [from, to) is one by the lines before and after both. */
  const takeAll = (runs: readonly { readonly text: string; readonly from: number; readonly to: number }[]): void => {
    for (;;) {
      const extra = (isBefore: (at: number) => boolean): number => out.reduce((n, c) => n + (isBefore(c.pieces[0] ?? 0) ? c.pieces.length - 1 : 0), 0);
      const [best] = runs
        .filter((r) => isLess(r.text) && Array.from({ length: r.to - r.from }, (_, k) => r.from + k).every(isFree))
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
  // A line is known in its pieces as it was, and as the other version has it.
  const byLetters = new Map([...less.keys()].flatMap((text) => [wholes[reads.indexOf(text)] ?? "", became.get(wholes[reads.indexOf(text)] ?? "") ?? ""].flatMap((x) => (x === "" ? [] : [[letters(x), text] as const])).reverse()));
  takeAll(
    there.flatMap((_, from) => {
      const runs: { text: string; from: number; to: number }[] = [];
      let [said, other, count] = ["", "", 0];
      for (let to = from; isPiece(from) && isFree(to) && (there[to] !== "" || isSpaced) && count < PIECES; to++) {
        if (there[to] === "") continue;
        said += letters(pieces[to] ?? "");
        other += letters(became.get(pieces[to] ?? "") ?? pieces[to] ?? "");
        count++;
        const text = byLetters.get(said) ?? byLetters.get(other);
        // Lines that the other version has as well are no pieces of another.
        if (count > 1 && text !== undefined && there.slice(from, to + 1).some((t) => more.has(t))) runs.push({ text, from, to: to + 1 });
      }
      return runs;
    }),
  );
  // Halves that were written in since have most of the line's words between them.
  const left = [...less].flatMap(([text, n]) => {
    const whole = wholes[reads.indexOf(text)] ?? "";
    return n <= 0 ? [] : [whole, became.get(whole)].flatMap((said) => (said === undefined ? [] : [{ text, said, words: wordsIn(said).map(letters) }]));
  });
  if (left.length === 0) return out;
  const words = pieces.map((p) => wordsIn(p).map(letters));
  takeAll(
    there.flatMap((_, j) => {
      if (!isPiece(j) || !isPiece(j + 1) || !more.has(there[j] ?? "") || !more.has(there[j + 1] ?? "")) return [];
      const both = new Set([...(words[j] ?? []), ...(words[j + 1] ?? [])]);
      return left
        .filter((l) => l.words.filter((w) => both.has(w)).length >= l.words.length * SHARED && areHalves(l.said, pieces[j] ?? "", pieces[j + 1] ?? ""))
        .map(({ text }) => ({ text, from: j, to: j + 2 }));
    }),
  );
  return out;
}

/** `known`: lines that the other version cut, each with its pieces there, which may stand here too with other words in them; `became`: what a line reads there. */
export function cutsBetween(xs: readonly string[], ys: readonly string[], known: readonly { readonly whole: string; readonly pieces: readonly string[] }[] = [], became: ReadonlyMap<string, string> = new Map()): Cut[] {
  for (const { whole, pieces } of known) {
    const a = xs.indexOf(whole);
    if (a < 0 || xs.lastIndexOf(whole) !== a || ys.includes(whole)) continue;
    const from = ys.findIndex((_, j) => j + pieces.length <= ys.length && pieces.some((p, k) => ys[j + k] === p && !xs.includes(p)) && pieces.every((p, k) => ys[j + k] === p || !xs.includes(ys[j + k] ?? "")));
    if (from < 0) continue;
    const b = pieces.map((_, k) => from + k);
    // The others are looked at without these.
    const [restA, restB] = [xs.flatMap((_, i) => (i === a ? [] : [i])), ys.flatMap((_, j) => (b.includes(j) ? [] : [j]))];
    const others = cutsBetween(restA.map((i) => xs[i] ?? ""), restB.map((j) => ys[j] ?? ""), known.filter((k) => k.whole !== whole), became);
    return [{ a: [a], b }, ...others.map((c) => ({ a: c.a.map((i) => restA[i] ?? 0), b: c.b.map((j) => restB[j] ?? 0) }))].filter((c) => [c.a, c.b].every((some) => some.every((x, k) => k === 0 || x === (some[k - 1] ?? 0) + 1)));
  }
  const cuts = piecesOf(xs, ys, became).map((c): Cut => ({ a: [c.whole], b: c.pieces }));
  const [as, bs] = [new Set(cuts.flatMap((c) => c.a)), new Set(cuts.flatMap((c) => c.b))];
  const joins = piecesOf(ys, xs, became).map((c): Cut => ({ a: c.pieces, b: [c.whole] }));
  return [...cuts, ...joins.filter((c) => !c.a.some((i) => as.has(i)) && !c.b.some((j) => bs.has(j)))];
}
