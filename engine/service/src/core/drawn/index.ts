// What Word draws wrong in a draft that its base did not have: words a fixed height cuts off (cut.ts), and headings
// a break leaves alone at a page's foot (headings.ts). Measured from the file, with no drawing, so a save can name
// them whether or not a converter is at hand.
import type { DocState } from "@agentic-office/contracts";
import { bindAnchors } from "../anchors/bind.ts";
import { viewOf } from "../projection/view.ts";
import { cutOff, type Drawn } from "./cut.ts";
import { strandedHeadings } from "./headings.ts";

export type { Drawn } from "./cut.ts";

function drawnIn(state: DocState): Drawn[] {
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  return [...cutOff(bound), ...strandedHeadings(bound)];
}

const where = (d: Drawn): string => `${d.anchor}\u0000${d.place}`;
const key = (d: Drawn): string => `${where(d)}\u0000${d.text}\u0000${d.words ?? ""}`;

/**
 * Each fault of `draft` that `base` did not have at the same place, in the same words and over the same words, as
 * the card holds it: its anchor and its words, and `before` where the base had a fault at that place, so a save
 * that rewrites the words of a box cut before it is not said to have made the cut.
 */
export function drawnSince(
  base: DocState,
  draft: DocState,
): { readonly anchor: Drawn["anchor"]; readonly text: string; readonly before?: true }[] {
  const had = drawnIn(base);
  const same = new Set(had.map(key));
  const at = new Set(had.map(where));
  return drawnIn(draft)
    .filter((d) => !same.has(key(d)))
    .map((d) => ({
      anchor: d.anchor,
      text: d.text,
      ...(at.has(where(d)) ? { before: true as const } : {}),
    }));
}
