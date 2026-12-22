// A picture's alt text as a line shows it: in a text's token, ⟦picture "Map", alt text "The two quays"⟧, or on the
// line of a floating one, ⟦floating picture "Map" · alt text "The two quays"⟧. The words in the quotes are the
// picture's, one line of them, a long text's end cut to …, which stands for the rest where it is left there.

/** The most signs of an alt text a line shows. */
const SHOWN = 120;

/** An alt text's words in one line, without the signs that end a token. */
const plain = (alt: string): string =>
  alt.replace(/⟦/gu, "[").replace(/⟧/gu, "]").replace(/\s+/gu, " ").trim();

/** The words a line shows of an alt text. */
export function shownAlt(alt: string): string {
  const words = plain(alt);
  return words.length <= SHOWN ? words : `${words.slice(0, SHOWN - 1).trimEnd()}…`;
}

/** Whether a line shows an alt text to its end. */
export const altWhole = (alt: string): boolean => plain(alt).length <= SHOWN;

/** The alt text that `typed` in place of the words shown of `alt` asks for: a … left at a cut one's end is its rest. */
export function askedAlt(alt: string, typed: string): string {
  const [words, shown] = [plain(alt), shownAlt(alt)];
  if (typed === shown) return alt;
  const cut = words.length > SHOWN && typed.endsWith("…");
  return cut ? `${typed.slice(0, -1)}${words.slice(shown.length - 1)}` : typed;
}

/** What a picture's token or line says of its alt text, "" for none. */
export const altLabel = (alt: string): string =>
  alt === "" ? "alt text absent" : `alt text "${shownAlt(alt)}"`;

/** The older words, no alt text and alt text present, are read too, as a folder an older ao wrote holds them. */
const ALT =
  /^(⟦(?:floating )?picture\b.*?)(?:, | · )(?:alt text "(.*)"|(alt text present)|alt text absent|no alt text)(?: · kept as is)?⟧$/su;

/** A picture's token parted: the picture, and its alt text, "" for none, null where the token only says it has one. */
interface PictureToken {
  readonly picture: string;
  readonly alt: string | null;
}

export function altOf(token: string): PictureToken | null {
  const m = ALT.exec(token);
  if (m === null) return null;
  return { picture: m[1] ?? "", alt: m[3] === undefined ? (m[2] ?? "") : null };
}

/**
 * What `now` in place of the token `was` asks of the same picture's alt text: its new words, "" to take it off, null
 * for nothing. undefined where the two are not one picture's.
 */
export function altAsked(was: string, now: string): string | null | undefined {
  const [a, b] = [altOf(was), altOf(now)];
  if (a === null || b === null || a.picture !== b.picture) return undefined;
  return a.alt === b.alt ? null : b.alt;
}

/** A text with its pictures' tokens less their alt text, which no revision records. */
export const withoutAlt = (text: string): string =>
  text.replace(/(⟦picture\b[^⟦⟧]*?), alt text (?:"[^⟦⟧]*"|absent|present)⟧/gu, "$1⟧");

/** Whether a text reads as written, a picture's token that only says it has alt text as one with any. */
export const readsAs = (wrote: string, now: string): boolean =>
  wrote === now ||
  (wrote.includes(", alt text present⟧") && withoutAlt(wrote) === withoutAlt(now));
