// Places of a deck's masters and layouts with no height or no width, as python-pptx leaves one that took its place from
// the master and of which a script set the left edge and the width alone: it writes 0 for the rest. The slides that
// place their own pieces look right, and each new slide has its title at the top edge with no room.
import type { Finding } from "@agentic-office/service/ao/check";
import type { DeckModel, PlaceholderModel } from "@agentic-office/service/core/pml";
import { putPlaces, takeOut } from "./deck-put-places.ts";
import type { DeckLook } from "./parts.ts";

interface Flat {
  readonly on: string;
  readonly place: PlaceholderModel;
}
const isFlat = ({ box }: PlaceholderModel): boolean => box !== null && (box.w === 0 || box.h === 0);
const flatIn = ({ masters }: DeckModel): Flat[] =>
  masters.flatMap((m) => [{ on: String(m.part), places: m.placeholders }, ...m.layouts.map((l) => ({ on: String(l.part), places: l.placeholders }))])
    .flatMap(({ on, places }) => places.filter(isFlat).map((place) => ({ on, place })));

export function flatPlaces({ was, now }: DeckLook): Finding[] {
  const had = was === null ? 0 : flatIn(was.deck).length;
  const flat = flatIn(now.deck);
  if (flat.length === 0 || flat.length <= had) return [];
  const titles = flat.some(({ place }) => /title/iu.test(place.type));
  const of = flat.every(({ place }) => place.box?.h === 0) ? "height" : "height or no width";
  const on = new Set(flat.map((f) => f.on)).size;
  const one = flat.length === 1;
  const put = new Set(was === null ? [] : putPlaces(was.deck, now.deck).map((p) => p.place));
  return [
    {
      key: "layout places with no height",
      at: on === 1 ? "a slide layout" : `${on} slide layouts`,
      seen: `${one ? "a place there has" : `${flat.length} places there have`} no ${of}${titles ? ", a title's among them, so a new slide has its title at the top edge with no room for it" : ", so a new slide has no room for what goes there"}`,
      fix: flat.every((f) => put.has(f.place))
        ? `${takeOut(one)}. python-pptx writes 0 for what is not set, once the left edge or the width is`
        : "Set the left edge, the top, the width and the height of each: python-pptx writes 0 for those not set, once one is, on a place that took them from the master",
      rank: 2,
    },
  ];
}
