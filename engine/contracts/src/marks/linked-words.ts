// Words that show their links and no other mark, as a text box's quotes hold them: [words](address) for each link.
import { linkTarget } from "./render.ts";
import { linksIn } from "./scan.ts";

/** A stretch of words, and the address or the "#" and bookmark they lead to; null: no link. */
export interface LinkedWords {
  readonly words: string;
  readonly target: string | null;
}

export const linkedForm = (of: readonly LinkedWords[]): string =>
  of.map((s) => (s.target === null ? s.words : `[${s.words}](${linkTarget(s.target)})`)).join("");

export function linkedWords(text: string): LinkedWords[] {
  const out: LinkedWords[] = [];
  let at = 0;
  for (const l of linksIn(text)) {
    if (l.from > at) out.push({ words: text.slice(at, l.from), target: null });
    out.push({ words: text.slice(l.from + 1, l.close), target: l.target });
    at = l.to;
  }
  if (at < text.length) out.push({ words: text.slice(at), target: null });
  return out;
}

/** What a reader sees of it. */
export const wordsAlone = (text: string): string =>
  linkedWords(text)
    .map((s) => s.words)
    .join("");

/** Each link's address, in order. */
export const targetsIn = (text: string): string[] =>
  linkedWords(text).flatMap((s) => (s.target === null ? [] : [s.target]));

/** Whether a link of `now` leads elsewhere than the one in its place in `was`. */
export const ledElsewhere = (was: string, now: string): boolean => {
  const had = targetsIn(was);
  return targetsIn(now).some((x, k) => x !== had[k]);
};
