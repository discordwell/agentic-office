// The typeface of a piece's words, `font Georgia` on its line: set on all of them, on a new piece as on one that
// stands. The theme's own is written as the theme's, so that it follows the theme, and the line then states none. What
// a face is drawn with here, copied with it from another line, asks nothing.
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { change, q, type At, type Change, type Problem } from "./change.ts";

export const isFont = (fact: string): boolean => /^fonts? \S/u.test(fact);

/** The faces a fact names, without what draws each of them here. */
const facesIn = (fact: string): string[] =>
  fact
    .replaceAll(/ \([^()]*\)/gu, "")
    .replace(/^fonts? /u, "")
    .split(/,\s*/u)
    .map((f) => f.trim())
    .filter((f) => f !== "");

const sameFace = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();

/** The fact a line's typeface asks; undefined where the line states none, or the one `was` states. */
export function fontTyped(facts: readonly string[], was?: string): string | undefined {
  const is = facts.find(isFont);
  if (is === undefined || (was !== undefined && facesIn(was).join() === facesIn(is).join())) return undefined;
  return is;
}

/** A typeface set on the words of a piece, `of` how the receipt names it; none, and why, where the line names two. */
export function fontSet(
  at: At,
  to: { readonly anchor: string; readonly expect: string; readonly slide: string; readonly after: string | null; readonly of: string },
  fact: string,
  problems: Problem[],
): Change[] {
  const [face, other] = facesIn(fact);
  if (face === undefined || other !== undefined) {
    problems.push({ at, why: `${q(fact)} names two typefaces: write the one its words should have, as \`font ${face ?? "X"}\`` });
    return [];
  }
  const op = { set: { font: face }, targets: [{ anchor: to.anchor, expect: to.expect }], departure: true, fontAsked: true };
  return [change(at, `${to.of} font set to ${face}`, "deck.style", op, [to.anchor], to.slide, to.after)];
}

/** The face a change sets on a piece's words; null for any other change. */
export function faceSet(c: Change): string | null {
  const set = c.op.set;
  if (c.tool !== "deck.style" || typeof set !== "object" || set === null || !("font" in set)) return null;
  return typeof set.font === "string" ? set.font : null;
}

/** Whether a line's fact shows a face set on its piece. */
export const showsFace = (fact: string, face: string): boolean => facesIn(fact).every((f) => sameFace(f, face));

/** Each theme's heading and body font as theme.md names it, as a line would state it: `font Calibri`. */
export const themeFonts = (theme: string): string[] =>
  [...theme.matchAll(/^theme ".*?: heading font (.+?) · body font (.+)$/gmu)].flatMap((m) => [m[1] ?? "", m[2] ?? ""].map((f) => `font ${facesIn(f)[0] ?? ""}`));
