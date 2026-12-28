// The typeface of a piece's words, `font Georgia` on its line: set on all of them, on a new piece as on one that
// stands; `Latin font Georgia` and `East Asian font SimSun`, as the line of words in two scripts shows them, that of
// one script's letters alone. The theme's own is written as the theme's, so that it follows the theme, and the line
// then states none. What a face is drawn with here, copied with it from another line, asks nothing.
import { lettersIn, scriptFont, SCRIPTS, type Script } from "@agentic-office/contracts/marks";
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { change, q, type At, type Change, type Problem } from "./change.ts";

/** Whose letters a fact sets: one script's, or every letter's. */
type Whose = Script | "all";
const FONT = /^(?:(Latin|East Asian|complex script) )?fonts? (?=\S)/iu;

export const isFont = (fact: string): boolean => FONT.test(fact);

const whoseOf = (fact: string): Whose => {
  const said = FONT.exec(fact)?.[1]?.toLowerCase();
  return SCRIPTS.find((s) => said !== undefined && scriptFont(s).toLowerCase() === `${said} font`) ?? "all";
};

/** A fact's kind in words, "East Asian font"; "font" for that of every letter. */
export const fontKind = (whose: Whose): string => (whose === "all" ? "font" : scriptFont(whose));

/** The faces a fact names, without what draws each of them here. */
const facesIn = (fact: string): string[] =>
  fact
    .replaceAll(/ \([^()]*\)/gu, "")
    .replace(FONT, "")
    .split(/,\s*/u)
    .map((f) => f.trim())
    .filter((f) => f !== "");

const sameFace = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();

const alike = (a: string, b: string): boolean => whoseOf(a) === whoseOf(b) && facesIn(a).join() === facesIn(b).join();

/** The facts by which a line asks a typeface: those it states that `was`, the line before, did not. */
export const fontsTyped = (facts: readonly string[], was: readonly string[] = []): string[] =>
  facts.filter((f) => isFont(f) && !was.some((w) => isFont(w) && alike(w, f)));

/** The scripts whose typeface a line that states others no longer does, though it names none for all its words. */
export function scriptsOff(facts: readonly string[], was: readonly string[]): Script[] {
  const now = facts.filter(isFont).map(whoseOf);
  return now.length === 0 || now.includes("all")
    ? []
    : was.filter(isFont).flatMap((f) => {
        const whose = whoseOf(f);
        return whose === "all" || now.includes(whose) ? [] : [whose];
      });
}

/** A line's facts and its words, on it and under it. */
export interface Worded extends Pick<PieceNode, "facts" | "text"> {
  readonly paras: readonly { readonly text: string }[];
}

/** All of a piece's words, whose letters say which typefaces draw them. */
export const pieceWords = (p: Worded): string => [p.text ?? "", ...p.paras.map((x) => x.text)].join("\n");

/** The piece whose words take a typeface, `of` how the receipt names it, and `words`, all of them. */
export interface FontOn {
  readonly anchor: string;
  readonly expect: string;
  readonly slide: string;
  readonly after: string | null;
  readonly of: string;
  readonly words: string;
}

/** `whose` letters' typeface set, or taken off (null). */
export const fontChange = (at: At, to: FontOn, whose: Whose, face: string | null): Change => {
  const set = whose === "all" ? { font: face } : { fonts: { [whose]: face } };
  const op = { set, targets: [{ anchor: to.anchor, expect: to.expect }], departure: true, fontAsked: true };
  const what = `${to.of} ${fontKind(whose)} ${face === null ? "taken off" : `set to ${face}`}`;
  return change(at, what, "deck.style", op, [to.anchor], to.slide, to.after);
};

/** A typeface set on the words of a piece; none, and why, where the fact names two or its words hold no letter it draws. */
export function fontSet(at: At, to: FontOn, fact: string, problems: Problem[]): Change[] {
  const whose = whoseOf(fact);
  const [face, other] = facesIn(fact);
  if (face === undefined || other !== undefined) {
    problems.push({ at, why: `${q(fact)} names two typefaces: write the one its words should have, as \`${fontKind(whose)} ${face ?? "X"}\`` });
    return [];
  }
  if (whose !== "all" && lettersIn(to.words, whose) === 0) {
    const letters = fontKind(whose).replace(/ font$/u, "");
    problems.push({ at, why: `${q(fact)} sets nothing, as its words hold no ${letters} letters: \`font ${face}\` is the typeface of all its words` });
    return [];
  }
  return [fontChange(at, to, whose, face)];
}

/** The face a change sets on a piece's words, and whose letters it draws; null for any other change. */
export function fontOf(c: Change): { readonly whose: Whose; readonly face: string } | null {
  const set = c.op.set;
  if (c.tool !== "deck.style" || typeof set !== "object" || set === null) return null;
  if ("font" in set && typeof set.font === "string") return { whose: "all", face: set.font };
  if (!("fonts" in set) || typeof set.fonts !== "object" || set.fonts === null) return null;
  const fonts: Readonly<Record<string, unknown>> = { ...set.fonts };
  const whose = SCRIPTS.find((s) => typeof fonts[s] === "string");
  return whose === undefined ? null : { whose, face: String(fonts[whose]) };
}

/**
 * Whether a piece's line shows a face a change set: each typeface it names for letters the face is set on is that one,
 * and one for all its words is it too.
 */
export const showsFont = (fact: string, set: NonNullable<ReturnType<typeof fontOf>>): boolean => {
  const whose = whoseOf(fact);
  return (whose === "all" || set.whose === "all" || whose === set.whose) && showsFace(fact, set.face);
};

/** Whether a line's fact shows a face set on its piece. */
export const showsFace = (fact: string, face: string): boolean => facesIn(fact).every((f) => sameFace(f, face));

/** Whether a line's fact is a typeface that draws `whose` letters. */
export const draws = (fact: string, whose: Whose): boolean =>
  isFont(fact) && (whose === "all" || ["all", whose].includes(whoseOf(fact)));

/** Each theme's heading and body font as theme.md names it, as a line would state it: `font Calibri`, `East Asian font DengXian`. */
export const themeFonts = (theme: string): string[] =>
  [...theme.matchAll(/^theme ".*?: (heading font .+)$/gmu)].flatMap((m) =>
    (m[1] ?? "").split(" · ").map((f) => {
      const [, east, face = ""] = /^(East Asian )?(?:heading|body) font (.+)$/u.exec(f) ?? [];
      return `${east ?? ""}font ${facesIn(face)[0] ?? ""}`;
    }),
  );
