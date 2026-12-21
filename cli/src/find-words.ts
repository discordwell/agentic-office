// How ao find matches words, in a deck and in a Word file: letter case aside, a figure with or without its separators
// and sign, and a space, a no-break space and ⍽ as one.
const spaced = (s: string): string => s.replace(/[⍽ ]/gu, " ").toLowerCase();

export const ANCHOR: RegExp = /\{[a-z0-9]{6}\}/gu;

/** The forms of the words a match is: as typed, and a figure's bare digits. */
export function formsOf(words: string): string[] {
  const typed = spaced(words.trim());
  const figure = /\d/u.test(typed) && /^[£$€¥]?\s*-?[\d.,\s]+%?$/u.test(typed);
  const bare = typed.replace(/[£$€¥,\s%]/gu, "");
  return figure && bare !== typed ? [typed, bare] : [typed];
}

export const hits = (text: string, forms: readonly string[]): boolean =>
  forms.some((f) => spaced(text).includes(f));

/** A long text cut to the stretch around its first match. */
export function around(text: string, forms: readonly string[]): string {
  const t = text.trim();
  const at = Math.max(0, ...forms.map((f) => spaced(t).indexOf(f)));
  if (t.length <= 100) return t;
  const from = Math.max(0, at - 40);
  return `${from > 0 ? "…" : ""}${t.slice(from, from + 100)}${from + 100 < t.length ? "…" : ""}`;
}
