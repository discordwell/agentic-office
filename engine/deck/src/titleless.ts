// A slide whose layout has a title placeholder that the slide does not hold: whatever its title reads in, a text box or
// nothing, the outline, a list of the slides and a screen reader find no title for it. Its file says so in a ⚑ line
// under its head line, with what to write: the layout's title is made by a box line's word or a `title:` line
// (placeholders.ts). A layout with no title placeholder, as Blank, gives none.
import { layoutOf, type DeckModel } from "@agentic-office/service/core/pml";

export const NO_TITLE =
  "⚑ this slide has no title, so the outline, a list of the slides and a screen reader find none: change `text box` to `title` on the line of the box that holds it, or write `title: words`";

const isTitle = (type: string | undefined): boolean => type === "title" || type === "ctrTitle";

/** The index of each slide whose layout has a title placeholder that the slide does not hold. */
export function titleless(deck: DeckModel): Set<number> {
  const out = new Set<number>();
  deck.slides.forEach((s, i) => {
    const wants = layoutOf(deck, s)?.placeholders.some((p) => isTitle(p.type)) ?? false;
    if (wants && !s.pieces.some((p) => isTitle(p.placeholder?.type))) out.add(i);
  });
  return out;
}
