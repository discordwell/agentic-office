// What became of words that a person typed by hand, in the text that stands in their place now.

const WORD = /\p{L}+|\p{N}+(?:[.,:/]\p{N}+)*/gu;
const tokens = (t: string): string[] => t.toLowerCase().match(WORD) ?? [];
const isFigure = (t: string): boolean => /\p{N}/u.test(t);
/** The words of `a` that `b` has not, each as often as it is missing. */
function less(a: readonly string[], b: readonly string[]): string[] {
  const left = new Map<string, number>();
  for (const t of b) left.set(t, (left.get(t) ?? 0) + 1);
  return a.filter((t) => {
    const n = left.get(t) ?? 0;
    if (n > 0) left.set(t, n - 1);
    return n === 0;
  });
}

const HALF = 0.5;
/** Words gone from what was typed that make it worded anew, and no slip put right: so many, and more than this share. */
const [SOME, QUARTER] = [2, 0.25];
/** The share of the shorter of two texts, by its longer words, that the other has too where it is that one worded anew. */
const THIRD = 1 / 3;
/** Letters of a longer word, and those that "leak" and "leaks" have in common. */
const LONG = 4;
const stems = (words: readonly string[]): string[] => words.filter((t) => t.length >= LONG).map((t) => t.slice(0, LONG));
/** Letters of a word that counts by itself. */
const WHOLE = 3;

/** "stands", "anew" in other words, with another "figure" in its place, or "lost". */
export type Fate = "stands" | "anew" | "figure" | "lost";

/**
 * What a text has of a change by hand from `was` to `now`: it "stands" where the text has each figure and nearly all the
 * words that this brought; the text says it "anew" in other words, or with another "figure" that is not the one there
 * was; and it is "lost" where what it took out is back, or nothing says it.
 */
export function fateOf(text: string, was: string, now: string): Fate {
  const [has, a, b] = [tokens(text), tokens(was), tokens(now)];
  const [brought, taken] = [less(b, a), less(a, b)];
  const missing = less(brought, has);
  const own = less(has, less(b, brought));
  const back = taken.length - less(taken, own).length;
  if (brought.length === 0) return back <= taken.length * HALF ? "stands" : "lost";
  const isFigureGone = missing.some(isFigure);
  const words = missing.filter((t) => t.length >= WHOLE).length;
  if (!isFigureGone && missing.length <= brought.length * HALF) return words < SOME || words <= brought.length * QUARTER ? "stands" : "anew";
  // Of a sentence in which only a figure was changed, the words around it tell that it is the same.
  const isSame = isFigureGone ? less(taken.filter(isFigure), own).length === taken.filter(isFigure).length && less(own, brought).some(isFigure) : true;
  const [theirs, there] = isFigureGone ? [stems(b), stems(has)] : [stems(brought), stems(less(has, a))];
  const kept = theirs.length - less(theirs, there).length;
  if (!isSame || kept === 0 || kept < Math.min(theirs.length, there.length) * THIRD) return "lost";
  return isFigureGone ? "figure" : "anew";
}
