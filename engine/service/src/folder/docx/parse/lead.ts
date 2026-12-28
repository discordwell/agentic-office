// The [ ] a line, or a cell's paragraph, starts with: its look words and its style tag.
import { bracketEnd, holdsRuleWidth, isFaceWord, isParaLookWord, remembering, runTogether, tableWidthOf } from "@agentic-office/contracts/marks";
import { atCommas } from "../diff/commas.ts";
import { mayBeFont } from "../diff/style-face.ts";
import { spacingWord } from "../diff/styles.ts";
import { isTableLook } from "./table-words.ts";
import { isMarkWord, MARK_WORDS } from "./word-look.ts";

/** What is kept of the words a [ ] holds: a document has a few hundred of them, in thousands of places. */
const WORDS = 1 << 16;

const LINE = /^\[([^\]^][^\]]*)\](?= |$)/u;
const CELL = /^\[([^\]^][^\]]*)\](?: |$)/u;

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

const OWN = [...MARK_WORDS, "size", "centered", "justified", "left-aligned", "right-aligned"].join("|");
/** A font's name with a look word in it, "bold" of "bold 14 pt" and "Georgia bold" of "Georgia bold 14 pt", is no font's. */
const MIXED = new RegExp(`(?:^|\\s)(?:${OWN})(?=\\s)`, "u");
export const isLook: (w: string) => boolean = remembering(
  (w) => isMarkWord(w) || isParaLookWord(w) || spacingWord(w, {}) || (isFaceWord(w) && !MIXED.test(w)),
  WORDS,
);

const MARKED = new RegExp(`^(\\S.*?)((?: (?:${MARK_WORDS.join("|")}|size))+) (\\d+(?:\\.\\d+)?)(?: pt)?$`, "u");
const SIZE = /^(?:(?:font|text) )?size (\d+(?:\.\d+)?)(?: ?pt)?$/u;
/** A colour alone, a figure among its six signs, so no word of six letters is one. */
const HEX = /^#?(?=[0-9A-F]*\d)([0-9A-F]{6})$/iu;
/** A width: no words run together with other look words are that small. */
export const THIN: RegExp = /^[0-4](?:\.\d+)? ?p[tx]$/iu;
/** The look words a part of a [ ] says: itself, or as the folder writes "size 14", "1F4E79" and "Georgia bold size 14". */
export function lookSaid(part: string): readonly string[] | null {
  if (THIN.test(part)) return null;
  if (isLook(part)) return [part];
  const size = SIZE.exec(part)?.[1];
  if (size !== undefined) return [`${size} pt`];
  const ink = HEX.exec(part)?.[1];
  if (ink !== undefined) return [`colour ${ink.toUpperCase()}`];
  const [, font = "", marks = "", points = ""] = MARKED.exec(part) ?? [];
  const face = `${font} ${points} pt`;
  return !mayBeFont(font) || MIXED.test(face) || !isFaceWord(face) ? null : [face, ...marksIn(marks)];
}
const marksIn = (words: string): string[] =>
  MARK_WORDS.filter((m) => ` ${words} `.includes(` ${m} `));

/**
 * The words of a line's or a cell paragraph's [ ], parted by " · ", or by commas or spaces alone where each is a look word,
 * as in [12 pt before, 3 pt after] and [centered bold 14 pt]; a style's name may hold a comma or a space, so any other
 * word with one is a word whole.
 */
export const leadWords: (words: string) => readonly string[] = remembering(
  (words) =>
    words
      .split(" · ")
      .flatMap((w) => atCommas(w, isLook))
      .flatMap((w) => (isLook(w) || holdsRuleWidth(w) ? [w] : (runTogether(w, lookSaid) ?? [w]))),
  WORDS,
);
const isTableWord = (w: string): boolean => isTableLook(w) || tableWidthOf(w) !== null;
/** The words of a table line's [ ], parted so; its widths hold commas of their own. */
export const tableWords = (words: string): string[] =>
  words
    .split(" · ")
    .flatMap((w) => atCommas(w, isTableWord))
    .flatMap((w) =>
      isTableWord(w) ? [w] : (runTogether(w, (x) => (isTableWord(x) ? [x] : null)) ?? [w]),
    );

/**
 * A style's name refused that is a style and look words typed with commas between, as "Subtitle, 12 pt after": the
 * words a [ ] takes of it, each alone; null for any other name, a font and its size among them, "Georgia, 14 pt".
 */
export function styleAtCommas(name: string): string[] | null {
  const parts = name.split(",").map((w) => w.trim());
  const size = parts.findIndex((w) => /^\d+(?:\.\d+)?(?: pt)?$/u.test(w));
  if (parts.length < 2 || !parts.some(isLook) || size > 0) return null;
  return parts.filter((w) => w !== "");
}
