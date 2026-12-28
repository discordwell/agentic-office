// What Word draws wrong in a draft that its base did not have: words a fixed height cuts off, or holds by a hair
// (cut.ts), and headings a break leaves alone at a page's foot (headings.ts). Measured from the file, with no drawing,
// so a save can name them whether or not a converter is at hand.
import type { DocState } from "@agentic-office/contracts";
import { bindAnchors } from "../anchors/bind.ts";
import { viewOf } from "../projection/view.ts";
import { keptWith } from "../kept.ts";
import { cutOff } from "./cut.ts";
import { strandedHeadings } from "./headings.ts";
import type { Drawn } from "./room.ts";

export type { Drawn } from "./room.ts";

/** All that Word draws wrong in `state`, and the words it holds by a hair. */
export function drawnIn(state: DocState): readonly Drawn[] {
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  return drawnBy(bound, [], () => [...cutOff(bound), ...strandedHeadings(bound)]);
}
const drawnBy = keptWith<readonly Drawn[]>();

interface Since extends Pick<Drawn, "anchor" | "text" | "hair"> {
  readonly before?: true;
}

const where = (d: Drawn): string => `${d.anchor}\u0000${d.place}`;
const key = (d: Drawn): string => `${where(d)}\u0000${d.text}\u0000${d.words ?? ""}`;
const held = (d: Drawn): string => `${d.anchor}\u0000${d.words ?? ""}`;

/**
 * Each fault of `draft` that `base` did not have at the same place, in the same words and over the same words, as
 * the card holds it: its anchor and its words, and `before` where the base had a fault at that place, so a save
 * that rewrites the words of a box cut before it is not said to have made the cut. Words that fit by a hair are said
 * where the base's had room, or were cut off, at that place: not where it held its own by a hair.
 */
export function drawnSince(base: DocState, draft: DocState, now: readonly Drawn[] = drawnIn(draft)): Since[] {
  const had = drawnIn(base);
  const faults = had.filter((d) => d.hair !== true);
  const hairs = had.filter((d) => d.hair === true);
  const same = new Set(faults.map(key));
  const at = new Set(faults.map(where));
  const own = new Set(hairs.flatMap((d) => [where(d), held(d)]));
  return now
    .filter((d) => (d.hair === true ? !own.has(where(d)) && !own.has(held(d)) : !same.has(key(d))))
    .map((d) => ({
      anchor: d.anchor,
      text: d.text,
      ...(d.hair === true ? { hair: true } : at.has(where(d)) ? { before: true } : {}),
    }));
}
