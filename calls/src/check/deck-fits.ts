// How the boxes of a deck stand on its slides, for check: words past their box, a box over another's words, what lies off
// the slide.
import { sideIn } from "../deck-pairs/places.ts";
import { misfitsIn } from "../deck/fits.ts";
import { openedDeck } from "../deck/open.ts";
import type { Found } from "./types.ts";

export function misfitsFound(file: Uint8Array): Found[] {
  const now = openedDeck(file);
  return now.ok ? misfitsIn(sideIn(now.file)).map(({ code, line, said }) => ({ code, line, said })) : [];
}
