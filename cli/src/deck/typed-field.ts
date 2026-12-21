// A slide's number written as a text box's words, `⟦slide number⟧`: the folder shows a field so, and a line's words
// make none, so the line is refused, saying which line puts the field in the deck's own number place.
import type { PieceNode } from "@agentic-office/service/ao/deck";

const NUMBER = "⟦slide number⟧";

export const FIELD_WHY =
  "a number is a field in the deck's number place: write `slide numbers: on` in deck.md, or a `slide number` line on this slide";

const wordsOf = (p: PieceNode): string => [p.text ?? "", ...p.paras.map((x) => x.text)].join("\n");

/** Whether the line's words name a slide number's field, where the piece's, as the base holds it, do not. */
export const typesNumber = (p: PieceNode, was: PieceNode | null): boolean =>
  wordsOf(p).includes(NUMBER) && (was === null || !wordsOf(was).includes(NUMBER));

/** The piece's line with its words as the base holds them. */
export const wordsKept = (p: PieceNode, was: PieceNode): PieceNode => ({
  ...p,
  text: was.text,
  paras: was.paras,
});
