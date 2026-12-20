// A fact an anchored piece's line gained that no save writes: an inset, a language, a table's style, or a word the
// line's reader does not know. Each is named with what to write instead, never read as nothing, so a save that writes
// nothing else does not answer that the file already holds the line.
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { q, type At, type Problem } from "./change.ts";
import { kindOf, NEAR } from "./kept-line.ts";
import { SHOWN } from "./new-piece.ts";

const WRITES =
  "a save writes `text N pt`, `words X on Y` and `fill X` on a piece's line, and a table's `widths`, `cell fills`, `cell text` and header mark";

const whyOf = (a: string, fact: string): string =>
  /^inset\b/u.test(fact)
    ? `{${a}}'s ${q(fact)} is shown only: a save does not change a box's inset, and its line shows the file's again. For more room write a larger w on its line, a smaller \`text N pt\`, or fewer words`
    : `{${a}}'s ${q(fact)} is no fact a save writes: ${WRITES}. Take it off the line`;

/** The problems of the facts `now` holds that `base` did not and a save does not write. */
export function unwrittenFacts(a: string, at: At, base: PieceNode, now: PieceNode): Problem[] {
  return now.facts
    .filter((f) => !base.facts.includes(f) && !SHOWN.test(f) && !NEAR.test(f) && kindOf(f) === null)
    .map((f) => ({ at, why: whyOf(a, f) }));
}
