// How the boxes of a deck stand on its slides, for check: words past their box, a box over another's words, what lies off
// the slide, all of it, or what is so since the deck as it was.
import { differenceOf } from "../deck-pairs/compare.ts";
import { sideIn } from "../deck-pairs/places.ts";
import { misfitsIn, newMisfits } from "../deck/fits.ts";
import { openedDeck } from "../deck/open.ts";
import type { Found } from "./types.ts";

export function misfitsFound(file: Uint8Array, was?: Uint8Array): Found[] {
  const [now, old] = [openedDeck(file), was === undefined ? null : openedDeck(was)];
  if (!now.ok || old?.ok === false) return [];
  const all = old === null ? misfitsIn(sideIn(now.file)) : newMisfits(differenceOf(sideIn(old.file), sideIn(now.file)));
  return all.map(({ code, line, said }) => ({ code, line, said }));
}
