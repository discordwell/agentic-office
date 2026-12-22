// The look a [ ] gives every word after it: a typeface, size or colour, bold, italic and underlined, and a language.
import type { InlineToken, Mark, RunLook } from "@agentic-office/contracts";
import {
  FACED,
  faceWords,
  isFaceWord,
  MARK_ORDER,
  overLook,
  readFace,
} from "@agentic-office/contracts/marks";

const MARKS: ReadonlyMap<string, Mark> = new Map([
  ["bold", "b"],
  ["italic", "i"],
  ["underlined", "u"],
]);
/** A word of a [ ] that marks all the words after it, bold, italic or underlined, unless a style has it for its name. */
export const isMarkWord = (w: string): boolean => MARKS.has(w);

/** The words of isMarkWord that are the names of styles the file's lines have. */
export type Styled = ReadonlySet<string>;
/** Those a file's text, as ao wrote it, shows: it writes no other of them in a [ ]. */
export const styledIn = (was: string): Styled =>
  new Set(
    [...MARKS.keys()].filter((w) =>
      new RegExp(`(?:^|[|}¶] )\\[(?:[^\\]\\n]* · )?${w}(?: · [^\\]\\n]*)?\\]`, "mu").test(was),
    ),
  );

/** A face's word with bold, italic or underlined beside it, as "Georgia 21 pt bold", parted; any other word whole. */
export function markedFace(word: string): string[] {
  const all = word.split(" ");
  const marks = all.filter(isMarkWord);
  const face = all.filter((w) => !isMarkWord(w)).join(" ");
  if (marks.length === 0 || (face !== "" && !isFaceWord(face))) return [word];
  return face === "" ? marks : [face, ...marks];
}

export interface WordLook {
  readonly look: RunLook;
  readonly marks: readonly Mark[];
}
export const NO_LOOK: WordLook = { look: {}, marks: [] };
/** What the face and mark words among `words` give; the others are passed over. */
export const wordLook = (words: readonly string[]): WordLook => ({
  look: readFace(words.filter(isFaceWord).join(" · ")) ?? {},
  marks: words.flatMap((w) => MARKS.get(w) ?? []),
});
/** The words `given` was read from, in one form. */
export const faceSaid = (given: WordLook): string[] => [
  ...faceWords(given.look),
  ...[...MARKS].flatMap(([word, m]) => (given.marks.includes(m) ? [word] : [])),
];
/** `inner` laid over `outer`. */
export const overWords = (outer: WordLook, inner: WordLook): WordLook => ({
  look: overLook(outer.look, inner.look),
  marks: [...outer.marks, ...inner.marks],
});

/** Words in the look `given` before them, but where their own { } says another. */
export function inLook(tokens: readonly InlineToken[], given: WordLook): InlineToken[] {
  const faced = Object.keys(given.look).length > 0;
  const lookOf = (own: RunLook | undefined): { readonly look?: RunLook } =>
    faced ? { look: overLook(given.look, own) } : own === undefined ? {} : { look: own };
  const marksOf = (own: readonly Mark[]): Mark[] =>
    MARK_ORDER.filter((m) => own.includes(m) || given.marks.includes(m));
  return tokens.map((t): InlineToken => {
    if (t.t === "link") return { ...t, children: inLook(t.children, given) };
    if (t.t === "text") return { ...t, marks: marksOf(t.marks), ...lookOf(t.look) };
    // A tab draws an underline and no other mark.
    if (t.t === "tab") {
      const marks = marksOf(t.marks ?? []).filter((m) => m === "u");
      return { ...t, ...(marks.length === 0 ? {} : { marks }), ...lookOf(t.look) };
    }
    return t.t === "atom" && FACED.has(t.atom) ? { ...t, ...lookOf(t.look) } : t;
  });
}
