// Words as they are compared between an old file and the one made from it: the ways one mark is written are one, and
// marks no reader sees are none.

const plain = (s: string): string =>
  s
    .normalize("NFKC")
    .replace(/[\u00ad\u200b-\u200f\u202a-\u202e\u2060-\u2069\ufeff]/gu, "")
    .replace(/[\u2010\u2011]/gu, "-");

export const wordsIn = (s: string): string[] => plain(s).split(/\s+/u).filter((w) => w !== "");

/** `words` without one of each of `taken`: a word that stands there twice is taken twice. */
function without(words: readonly string[], taken: readonly string[]): string[] {
  const left = new Map<string, number>();
  for (const w of taken) left.set(w, (left.get(w) ?? 0) + 1);
  return words.filter((w) => {
    const n = left.get(w) ?? 0;
    if (n > 0) left.set(w, n - 1);
    return n === 0;
  });
}

/**
 * The words that stand in `was` and not in `now`, and those in `now` alone, each in its order. Words one file cuts
 * where the other does not, as at a text box's anchor, are the same words.
 */
export function wordsApart(
  was: readonly string[],
  now: readonly string[],
): { readonly gone: readonly string[]; readonly come: readonly string[] } {
  const [gone, come] = [without(was, now), without(now, was)];
  return gone.join("") === come.join("") ? { gone: [], come: [] } : { gone, come };
}
