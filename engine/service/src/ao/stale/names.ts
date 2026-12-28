// The names a text gives: runs of words with a capital, small words such as "of" and "&" between them, as "Quillmere
// Office", "Bree & Colt Ltd" and "Jan van Dell". What a save changed in one is its core: the words left when those both
// names share at either end are taken off, so "Bree & Colt Ltd" to "Colt Marine Ltd" is "Bree & Colt" to "Colt Marine".
import { DAY_NAMES } from "./dates.ts";

export interface NameIn {
  readonly k: "name";
  readonly text: string;
  readonly at: number;
}

const WORD = "\\p{Lu}[\\p{L}\\p{N}’'.-]*[\\p{L}\\p{N}]|\\p{Lu}\\.?";
const SMALL = "(?:&|and|of|the|de|del|della|di|da|do|dos|van|von|der|den|la|le|et|und|en|og|och|y|e|i)";
const NAME = new RegExp(`(?<![\\p{L}\\p{N}@./])(?:${WORD})(?:[ \\u00a0](?:${SMALL}[ \\u00a0]){0,2}(?:${WORD}))*(?!\\p{L}|@)`, "gu");
const POSSESSIVE = /['’]s?$/u;

/** Each name in the text, in its order: its possessive ending is no part of it, nor is a day's or a month's name one. */
export function namesIn(text: string): NameIn[] {
  return [...text.matchAll(NAME)].flatMap((m): NameIn[] => {
    const name = m[0].replace(POSSESSIVE, "");
    return DAY_NAMES.has(name.toLowerCase()) ? [] : [{ k: "name", text: name, at: m.index }];
  });
}

export const wordsOf = (name: string): string[] => name.split(/[ \u00a0]+/u);
const letters = (s: string): number => s.replace(/[^\p{L}\p{N}]/gu, "").length;

/** Two names less the words they share at either end; null where nothing telling is left of either. */
export function coreOf(was: string, now: string): { readonly was: string; readonly now: string } | null {
  const [a, b] = [wordsOf(was), wordsOf(now)];
  while (a.length > 0 && b.length > 0 && a[0] === b[0]) [a, b].forEach((x) => x.shift());
  while (a.length > 0 && b.length > 0 && a.at(-1) === b.at(-1)) [a, b].forEach((x) => x.pop());
  const [x, y] = [a.join(" "), b.join(" ")];
  return letters(x) < 4 || letters(y) < 2 ? null : { was: x, now: y };
}

const escaped = (s: string): string => s.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");
const blank = (m: string): string => "\u0000".repeat(m.length);
/** An e-mail or web address, whose words name a mailbox or a site. */
const ADDRESS = /\S+@\S+|\S*(?:https?:|www\.)\S+/gu;

/** The names as whole words, one of them at a time: "&" for "and" and the other way round, either apostrophe. */
function pattern(names: readonly string[], flags: string): RegExp {
  const forms = names.map((name) =>
    wordsOf(name)
      .map((w) => (/^(?:&|and)$/iu.test(w) ? "(?:&|and|AND)" : escaped(w).replace(/['’]/gu, "['’]")))
      .join("[ \\u00a0]"),
  );
  return new RegExp(`(?<![\\p{L}\\p{N}])(?:${forms.join("|")})(?![\\p{L}\\p{N}])`, flags);
}

export interface Held {
  readonly at: number;
  readonly text: string;
}

/**
 * Where the text holds the name as whole words, in its own letters or all in capitals, but never in an address or in
 * `now`, the name that took its place, where that holds the old one's words; null where it does not.
 */
export const holdsName = (text: string, was: string, now: string): Held | null => nameFinder(was, now)(text);

/** `holdsName` for many texts. */
export function nameFinder(was: string, now: string): (text: string) => Held | null {
  const [old, anew] = [pattern([was, was.toUpperCase()], "u"), pattern([now], "gu")];
  return (text) => {
    // Most texts of a long file do not hold it at all, and the search for addresses takes its time.
    if (!old.test(text)) return null;
    const m = old.exec(text.replace(ADDRESS, blank).replace(anew, blank));
    return m === null ? null : { at: m.index, text: m[0] };
  };
}
