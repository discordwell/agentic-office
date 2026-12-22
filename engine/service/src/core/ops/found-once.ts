// A longer quote for words a paragraph holds several times, by which the next call or save names the first place.

/** The most words a longer quote takes in beside the words asked for; past them a place's number names it better. */
const MORE = 4;
const WORD = /[\p{L}\p{N}]+(?:['’-][\p{L}\p{N}]+)*/gu;
/** An object's token, which a quote holds whole or not at all, and what ends the quote of a comment's folder line. */
const NOT_QUOTED = /[⟦⟧]|"(?: #\d+)?: /u;

/**
 * The shortest run of whole words of `text` that takes in `hit` and is found `once`, words before it first; undefined
 * where none is, as in a sentence that repeats whole.
 */
export function longerQuote(
  text: string,
  hit: { readonly from: number; readonly to: number },
  once: (quote: string) => boolean,
): string | undefined {
  const words = [...text.matchAll(WORD)].map((m) => ({ from: m.index, to: m.index + m[0].length }));
  const starts = [hit.from, ...words.flatMap((w) => (w.from < hit.from ? [w.from] : [])).reverse()];
  const ends = [hit.to, ...words.flatMap((w) => (w.to > hit.to ? [w.to] : []))];
  for (let more = 1; more <= MORE; more++)
    for (let after = 0; after <= more; after++) {
      const [from, to] = [starts[more - after], ends[after]];
      const quote = from === undefined || to === undefined ? "" : text.slice(from, to);
      if (quote !== "" && !NOT_QUOTED.test(quote) && once(quote)) return quote;
    }
  return undefined;
}
