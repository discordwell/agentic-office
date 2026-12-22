// The facts of a piece's line typed with commas or spaces alone between them, `text 24 pt bold` or `fill DDEBF7, centered`,
// where the folder parts them by ` · `, and those typed in other words, `size 24`; and bold and italic on a piece's
// line, which are the marks of its words, `**words**`.
import { runTogether } from "@agentic-office/contracts/marks";
import { anchoredMeant } from "./anchored.ts";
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
const FONT = /^font (?:\p{Lu}[\p{L}\d]*)(?: \p{Lu}[\p{L}\d]*)*$/u;
/** The same facts in other words, each with the fact it is. */
const ALSO: readonly (readonly [RegExp, (m: RegExpExecArray) => string])[] = [
  [fact(`(?:(?:font |text )?size |text )(${N})(?: ?pt)?|(${N}) ?pt`), (m) => `text ${m[1] ?? m[2] ?? ""} pt`],
  [fact(`(?:(?:text|font|words) )?colou?r (${COLOUR})`), (m) => `words ${m[1] ?? ""}`],
  [fact(`(?:line|border|outline) (${COLOUR}) (${N}) ?pt`), (m) => `outline ${m[2] ?? ""} pt ${m[1] ?? ""}`],
  [fact(`(?:line|border) (${N}) ?pt (${COLOUR})`), (m) => `outline ${m[1] ?? ""} pt ${m[2] ?? ""}`],
];

function factSaid(part: string): readonly string[] | null {
  if (FONT.test(part) || anchoredMeant(part) !== null || WHOLE.some((form) => form.test(part))) return [part];
  for (const [form, is] of ALSO) {
    const m = form.exec(part);
    if (m !== null) return [is(m)];
  }
  return null;
}
const BOXED = /^(x \S+ y \S+ w [\d.]+ h [\d.]+),? (?=\S)/u;
/**
 * The facts a part of a piece's line holds, its box before them; the part itself where it runs none together. `stray`: a
 * word of none among them is a part of its own.
 */
export function factsIn(part: string, stray: boolean): readonly string[] {
  const box = BOXED.exec(part);
  const facts = runTogether(part.slice(box?.[0].length ?? 0), factSaid, stray);
  return facts === null ? [part] : [...(box === null ? [] : [box[1] ?? ""]), ...facts];
}

const LED = /^\s*\[([^[\]]+)\]\s+(?=\S)/mu;
/** The look typed in a [ ] before a paragraph's words, as a Word file's folder takes one, and its facts; null for words. */
export function bracketedLook(text: string): { readonly typed: string; readonly facts: readonly string[] } | null {
  const typed = LED.exec(text)?.[1] ?? "";
  const facts = typed.split(" · ").map((w) => runTogether(w, factSaid));
  return facts.some((f) => f === null || f.length === 0) ? null : { typed: `[${typed}]`, facts: facts.flatMap((f) => f ?? []) };
}

const MARKS: Readonly<Record<string, string>> = { bold: "**", italic: "*" };
/** Words between the marks, those of their own that say the same left out; words of nothing but spaces take none. */
const marked = (text: string, mark: string): string =>
  text.trim() === "" ? text : `${mark}${mark === "**" ? text.replace(/(?<!\\)\*\*/gu, "") : text}${mark}`;

/** A piece's words with the bold and italic among its line's facts on every line of them, and its other facts. */
export function marksOnWords<P extends Pick<ParaNode, "text">>(piece: {
  readonly facts: readonly string[];
  readonly text: string | null;
  readonly paras: readonly P[];
}): { readonly facts: readonly string[]; readonly text: string | null; readonly paras: readonly P[] } {
  const marks = piece.facts.flatMap((f) => MARKS[f] ?? []);
  const wordless = (piece.text ?? "") === "" && piece.paras.length === 0;
  if (marks.length === 0 || wordless) return piece;
  const on = (text: string): string => marks.toSorted().reduce(marked, text);
  return {
    facts: piece.facts.filter((f) => MARKS[f] === undefined),
    text: piece.text === null ? null : on(piece.text),
    paras: piece.paras.map((p) => ({ ...p, text: on(p.text) })),
  };
}
