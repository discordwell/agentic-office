// A table or a chart under a title of two lines, in a deck of ao's own starter: its content starts right under a title of
// one, so a new piece stands a quarter of an inch under the words (deck-write/content-area.ts). That is its place there,
// a little lower than its layout has it.
import type { Box } from "@agentic-office/types";
import { masterOf, type DeckModel, type PieceModel, type SlideModel } from "../pml/index.ts";
import { isStarter } from "../starters/pptx-themes.ts";

const IN = 914_400;
/** The least space between the words of a title and the fill or the rules of a piece under them. */
export const UNDER_TITLE: number = Math.round(IN / 4);
/** The most a title's second line lowers a piece: the space, and the gap from a title's box to its content's. */
const MOST = 0.32 * IN;

export function starterSlide(deck: DeckModel, slide: SlideModel): boolean {
  const master = masterOf(deck, slide);
  return master !== null && isStarter(master);
}

/** Whether a table or a chart stands lower than `place`, its layout's, by what a title of two lines takes. */
export function clearsTitle(deck: DeckModel, slide: SlideModel, p: PieceModel, place: Box): boolean {
  const down = p.box.y - place.y;
  const { box } = p;
  return (
    p.placeholder !== null &&
    (p.kind === "table" || p.kind === "chart") &&
    Math.abs(box.x - place.x) < IN / 50 &&
    Math.abs(box.w - place.w) < IN / 50 &&
    down > 0 &&
    down <= MOST &&
    starterSlide(deck, slide)
  );
}
