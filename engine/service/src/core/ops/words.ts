// What a word is, for the word diff and every count of words. Their folded look-alikes, and ":" or
// "/" between digits, go inside too.
const START = "[\\p{L}\\p{N}]";
/** Letters, digits, combining marks, and the invisible characters folding drops, so a folded word stays whole. */
const BODY = "[\\p{L}\\p{N}\\p{M}\\u00ad\\u200b-\\u200d\\u2060]*";
const INNER =
  "(?:['.,\\-\\u2010-\\u2015\\u2212\\u2018\\u2019\\u201a\\u201b\\u2032]|(?<=\\p{N})[:/](?=\\p{N}))";

/** One word, as a regular expression's source. */
export const WORD_SOURCE: string = `(?:\\p{Sc}(?=\\p{N}))?${START}${BODY}(?:${INNER}${START}${BODY})*(?:(?<=\\p{N})%)?`;

const ALL = new RegExp(WORD_SOURCE, "gu");
const ONE = new RegExp(`^(?:${WORD_SOURCE})$`, "u");

/** The words of a text, in order. */
export const words = (text: string): string[] => text.match(ALL) ?? [];

/** True when the whole token is one word. */
export const isWord = (token: string): boolean => ONE.test(token);
