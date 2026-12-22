// The [ ] a line, or a cell's paragraph, starts with: its look words and its style tag.
import { bracketEnd, isFaceWord, isParaLookWord } from "@agentic-office/contracts/marks";
import { spacingWord } from "../diff/styles.ts";
import { isTableLook } from "./table-words.ts";

const LINE = /^\[([^\]^][^\]]*)\](?= |$)/u;
const CELL = /^\[([^\]]+)\](?: |$)/u;

/** `m`, unless the text's first [ opens a span whose words hold brackets, as in [\[Issue\] \[Date\]]{colour 808080}. */
function unlessSpan(m: RegExpExecArray | null): RegExpExecArray | null {
  if (m?.[1]?.endsWith("\\") !== true) return m;
  const end = bracketEnd(m.input, 0);
  return end > 0 && /^[{(]/u.test(m.input.slice(end + 1)) ? null : m;
}

/** A line's leading [ ], its words in group 1; the space after it is not part of the match. */
export const lineLead = (text: string): RegExpExecArray | null => unlessSpan(LINE.exec(text));
/** A cell paragraph's leading [ ], its words in group 1, with the space after it. */
export const cellLead = (text: string): RegExpExecArray | null => unlessSpan(CELL.exec(text));

const isLook = (w: string): boolean => isParaLookWord(w) || spacingWord(w, {}) || isFaceWord(w);

/** `word`, or the words it holds where commas part them and `look` reads each. */
function atCommas(word: string, look: (w: string) => boolean): string[] {
  if (!word.includes(",") || look(word)) return [word];
  const parts = word.split(",").map((w) => w.trim());
  // A list's own commas part its stops, "tabs 36 pt, 72 pt", which alone read as sizes.
  return parts.every((w) => look(w) && !w.startsWith("tabs ")) ? parts : [word];
}

/**
 * The words of a line's or a cell paragraph's [ ], parted by " · ", or by commas where each is a look word, as in
 * [12 pt before, 3 pt after]; a style's name may hold a comma, so any other word with one is a word whole.
 */
export const leadWords = (words: string): string[] =>
  words.split(" · ").flatMap((w) => atCommas(w, isLook));
/** The words of a table line's [ ], parted so; its widths hold commas of their own. */
export const tableWords = (words: string): string[] =>
  words.split(" · ").flatMap((w) => atCommas(w, isTableLook));

/**
 * A style's name refused that is a style and look words, or look words and bold, typed with commas between, as
 * "Subtitle, 12 pt after": the words a [ ] takes of it, each alone; null for any other name, a font and its size
 * among them, "Georgia, 14 pt".
 */
export function styleAtCommas(name: string): string[] | null {
  const parts = name.split(",").map((w) => w.trim());
  const size = parts.findIndex((w) => /^\d+(?:\.\d+)?(?: pt)?$/u.test(w));
  if (parts.length < 2 || !parts.some(isLook) || size > 0) return null;
  return parts.filter((w) => w !== "" && !/^(?:bold|italic|underlined)$/iu.test(w));
}
