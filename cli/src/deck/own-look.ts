// What the line of a new piece gives of its look where the piece is made as a copy: the facts the copied piece does not
// have, its text's size, typeface, alignment and spacing, its words' colour, its fill, its outline and its link, each set once the
// copy stands. A band put in between two others takes the box of one and its own fill in one save.
import type { PieceNode } from "@agentic-office/service/ao/deck";
import type { At, Change, Problem } from "./change.ts";
import { colourChanges, namesColours } from "./diff-colours.ts";
import { outlineChanges } from "./diff-outline.ts";
import { isMeasured, isWrittenOn } from "./facts.ts";
import { boxSize, nameToken, newFont, newLink, newParas, pieceToken, type NewPieceAt } from "./new-piece.ts";
import { linkIn } from "./piece-link.ts";

/** The facts of a new line its copy does not come with: those a save sets on a piece of its kind, and the others. */
export function ownFacts(facts: readonly string[], above: PieceNode): { readonly set: string[]; readonly other: string[] } {
  const own = facts.filter((f) => !isMeasured(f) && !above.facts.includes(f));
  return { set: own.filter((f) => isWrittenOn(f, above)), other: own.filter((f) => !isWrittenOn(f, above)) };
}

/** The steps that set `set`, of a line's `facts`, on the copy of `above` made at `p`; null where one names no value.
 *  `words`: the piece as typed, whose own words a typeface is set on. */
export function ownLook(
  p: NewPieceAt,
  at: At,
  usual: string | null,
  above: PieceNode,
  facts: readonly string[],
  problems: Problem[],
  words: PieceNode = above,
): Change[] | null {
  const { set } = ownFacts(facts, above);
  const target = { anchor: pieceToken(p.key), expect: nameToken(p.key), slide: p.slide };
  const found: Problem[] = [];
  const now = { ...above, facts: set };
  const out = [
    ...boxSize(p, now, found),
    ...newFont(p, at, { ...words, facts: set }, found),
    ...newParas(p, at, set, found),
    ...newLink(p, at, { ...above, facts }, linkIn(above.facts)),
    ...(set.some(namesColours)
      ? colourChanges(at, target, { base: above, now, usual, back: undefined, behind: [], filled: undefined }, found)
      : []),
    ...outlineChanges(at, target, above, now, found),
  ];
  problems.push(...found);
  return found.length > 0 ? null : out.map((x) => ({ ...x, after: p.key }));
}
