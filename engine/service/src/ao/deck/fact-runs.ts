// The facts of a piece's line typed with commas or spaces alone between them, `text 24 pt bold` or `fill DDEBF7, centered`,
// where the folder parts them by ` · `, and those typed in other words, `size 24`; and bold and italic on a piece's
// line, which are the marks of its words, `**words**`.
import { runTogether } from "@agentic-office/contracts/marks";
import { anchoredMeant } from "./anchored.ts";
import { colourOf, edgeBare, factMeant } from "./fact-words.ts";
import type { ParaNode } from "./tree.ts";

const N = String.raw`\d+(?:\.\d+)?`;
const COLOUR = "#?[0-9A-Fa-f]{6}|accent[1-6]|(?:tx|bg|dk|lt)[12]";
const fact = (form: string): RegExp => new RegExp(`^(?:${form})$`, "u");
/** The facts a line sets of its piece's words, fill and outline, each whole. */
const WHOLE: readonly RegExp[] = [
  fact(`text ${N} pt`),
  fact("centered|left-aligned|right-aligned|justified|bold|italic"),
  fact(`line ${N}|${N} pt (?:before|after)`),
  fact(`(?:words|fill) (?:${COLOUR})|no fill|no outline`),
  fact(`outline ${N} pt (?:${COLOUR})`),
  fact(String.raw`link https?://\S+`),
];
/** The colours of words that have several, as a line shows them: one fact, its commas its own. */
const SEVERAL = fact(`words (?:${COLOUR})(?:, (?:${COLOUR}))+(?: on .+)?`);
const FONT = /^font (?:\p{Lu}[\p{L}\d]*)(?: \p{Lu}[\p{L}\d]*)*$/u;

function factSaid(part: string): readonly string[] | null {
  if ((FONT.test(part) && colourOf(part.slice(5)) === null) || anchoredMeant(part) !== null || WHOLE.some((form) => form.test(part))) return [part];
  const said = edgeBare(part) ? null : factMeant(part);
  return said === null ? null : [said];
}
const BOXED = /^(x \S+ y \S+ w [\d.]+ h [\d.]+),? (?=\S)/u;
/**
 * The facts a part of a piece's line holds, its box before them; the part itself where it runs none together. `stray`: a
 * word of none among them is a part of its own.
 */
export function factsIn(part: string, stray: boolean): readonly string[] {
  if (SEVERAL.test(part)) return [part];
  const whole = edgeBare(part) ? factMeant(part) : null;
  if (whole !== null) return [whole];
  const box = BOXED.exec(part);
  const facts = runTogether(part.slice(box?.[0].length ?? 0), factSaid, stray);
  return facts === null ? [part] : [...(box === null ? [] : [box[1] ?? ""]), ...facts];
}

const LED = /^\s*\[([^[\]]+)\]\s+(?=\S)/mu;
const ENDED = /(?<=\S)\s+\[([^[\]]+)\]\s*$/mu;
/** The marks of a slide's words, by the look each is; the last two go before no other fact of a piece's line. */
const MARKS: Readonly<Record<string, readonly [string, string]>> = {
  bold: ["**", "**"],
  italic: ["*", "*"],
  underlined: ["<u>", "</u>"],
  "struck through": ["~~", "~~"],
};
const LOOK_WORDS: Readonly<Record<string, string>> = { italics: "italic", underline: "underlined", underlined: "underlined", strikethrough: "struck through" };
const lookSaid = (part: string): readonly string[] | null => {
  const word = LOOK_WORDS[part.toLowerCase()];
  return word === undefined ? factSaid(part) : [word];
};

/** The facts of a look typed beside a line's words, parted by ` · ` or run together; null for words. */
function looksOf(typed: string): readonly string[] | null {
  const facts = typed.split(" · ").map((w) => runTogether(w, lookSaid));
  return facts.some((f) => f === null || f.length === 0) ? null : facts.flatMap((f) => f ?? []);
}

/** The facts of a look typed after a line's words; null for words, as a colour's name alone there is. */
export const looksAfter = (typed: string): readonly string[] | null => (colourOf(typed) === null ? looksOf(typed) : null);

/**
 * The look typed in a [ ] before a paragraph's words, as a Word file's folder takes one, or after them, and its facts;
 * null for words.
 */
export function bracketedLook(text: string): { readonly typed: string; readonly facts: readonly string[] } | null {
  const led = LED.exec(text)?.[1];
  const typed = led ?? ENDED.exec(text)?.[1] ?? "";
  const facts = led === undefined ? looksAfter(typed) : looksOf(typed);
  return facts === null ? null : { typed: `[${typed}]`, facts };
}

/** Words between a look's marks, those of their own that say the same left out; words of nothing but spaces take none. */
const marked = (text: string, [open, close]: readonly [string, string]): string =>
  text.trim() === "" ? text : `${open}${open === "**" ? text.replace(/(?<!\\)\*\*/gu, "") : text}${close}`;

/** Words with the marks of these looks; null where one of them is no mark. */
export function markedAs(text: string, looks: readonly string[]): string | null {
  // The bold last, so that the ** of the words that goes is their own.
  const marks = looks.toSorted().toReversed().map((f) => MARKS[f]);
  if (marks.length === 0 || marks.includes(undefined)) return null;
  return marks.reduce<string>((t, m) => (m === undefined ? t : marked(t, m)), text);
}

/** A piece's words with the bold and italic among its line's facts on every line of them, and its other facts. */
export function marksOnWords<P extends Pick<ParaNode, "text">>(piece: {
  readonly facts: readonly string[];
  readonly text: string | null;
  readonly paras: readonly P[];
}): { readonly facts: readonly string[]; readonly text: string | null; readonly paras: readonly P[] } {
  const marks: readonly string[] = piece.facts.filter((f) => f === "bold" || f === "italic");
  const wordless = (piece.text ?? "") === "" && piece.paras.length === 0;
  if (marks.length === 0 || wordless) return piece;
  const on = (text: string): string => markedAs(text, marks) ?? text;
  return {
    facts: piece.facts.filter((f) => !marks.includes(f)),
    text: piece.text === null ? null : on(piece.text),
    paras: piece.paras.map((p) => ({ ...p, text: on(p.text) })),
  };
}
