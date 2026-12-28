// What is worked out of one slide and of all it inherits from, kept with the slide: a write makes a new deck that holds
// each slide it did not touch as it was, and what was worked out of those holds in it too.
import type { DeckModel, SlideModel } from "./model.ts";

/** What of its deck a slide's looks and places are worked out of. */
type Ground = Pick<DeckModel, "masters" | "notesMaster" | "defaultTextStyle" | "tableStyles" | "size">;

const sameGround = (a: Ground, b: Ground): boolean =>
  a.notesMaster === b.notesMaster &&
  a.defaultTextStyle === b.defaultTextStyle &&
  a.tableStyles === b.tableStyles &&
  a.size.cx === b.size.cx &&
  a.size.cy === b.size.cy &&
  a.masters.length === b.masters.length &&
  a.masters.every((m, k) => m === b.masters[k]);

type Values = Map<string, unknown>;

/** Of each slide, by the grounds it was last looked at on: a deck is read as it is and with the table styles PowerPoint adds. */
const LAST = new WeakMap<SlideModel, readonly { readonly ground: Ground; readonly values: Values }[]>();
const GROUNDS = 2;
const IN_DECK = new WeakMap<DeckModel, WeakMap<SlideModel, Values>>();

function valuesOf(deck: DeckModel, slide: SlideModel): Values {
  let slides = IN_DECK.get(deck);
  if (slides === undefined) IN_DECK.set(deck, (slides = new WeakMap()));
  const hit = slides.get(slide);
  if (hit !== undefined) return hit;
  const last = LAST.get(slide) ?? [];
  const had = last.find((x) => sameGround(x.ground, deck));
  const { masters, notesMaster, defaultTextStyle, tableStyles, size } = deck;
  const now = had ?? { ground: { masters, notesMaster, defaultTextStyle, tableStyles, size }, values: new Map<string, unknown>() };
  LAST.set(slide, [now, ...last.filter((x) => x !== had)].slice(0, GROUNDS));
  const { values } = now;
  slides.set(slide, values);
  return values;
}

/** `make`'s answer for `key`, worked out once for the slide: it reads nothing of the deck but the slide and its Ground. */
export function onceForSlide<T>(deck: DeckModel, slide: SlideModel, key: string, make: () => T): T {
  const values = valuesOf(deck, slide);
  if (!values.has(key)) values.set(key, make());
  return values.get(key) as T;
}
