// What a ⚑ may call the deck's: "where the deck's other tables are 18 pt" holds a piece to a look or a place its layout
// states, or that is a habit of the pieces that stood before the save. A habit that takes the pieces the save itself
// added, as where one save writes three tables at 18 pt and a fourth at 14, is what was asked for and no way of the
// deck's: no ⚑ holds a piece to it, nor does one at a later save on a piece that save leaves as it is.
import type { DeckFlag, PieceView, PlaceClass } from "@agentic-office/contracts";
import { departureWords, PUT_BACK } from "@agentic-office/service/ao/deck";
import { habitOfLot, placeClasses, placeOfLot, textClasses, type Lot } from "@agentic-office/service/core/pieces";
import { pieceAt, type DeckModel, type PieceModel } from "@agentic-office/service/core/pml";
import { changedBy, type OnFlag } from "./backs.ts";
import type { Before } from "./lone-words.ts";

/** Whether each value a ⚑ holds a piece to is the deck's own, by the pieces in `lot` where it is a habit. */
function ofLot(deck: DeckModel, f: DeckFlag, m: PieceModel | undefined, lot: Lot): boolean {
  if (f.flag !== "departs") return true;
  const d = f.departure;
  if (d.kind === "place_differs") {
    const { placed, of } = placeClasses(deck);
    const at = placed.find((p) => p.piece === m);
    const place = at === undefined ? undefined : of.get(at);
    return place === undefined || placeOfLot(deck, place, lot);
  }
  if (d.kind !== "look_differs") return true;
  const set = textClasses(deck);
  const klass = set.classes.find((c) => c.id === d.klass);
  return klass === undefined || d.diffs.every((x) => habitOfLot(set, klass, x.prop, lot));
}

/** Whether a ⚑ holds a placeholder to what its layout states, by no other piece's look or place. */
export const statedFor =
  (deck: DeckModel, models: ReadonlyMap<PieceView, PieceModel>): OnFlag =>
  (v, f) =>
    v.placeholder !== null && ofLot(deck, f, models.get(v), () => false);

/**
 * Whether a ⚑ holds a piece to what a save added, and is not shown. `anchors`: each piece's anchor. `was`: the folder
 * before the save, null where no save is made.
 */
export function heldToAdded(
  deck: DeckModel,
  anchors: ReadonlyMap<PieceModel, string>,
  was: Before | null,
): OnFlag {
  if (was === null) return () => false;
  const models = new Map([...anchors].map(([m, a]) => [a, m] as const));
  const stood: Lot = (slide, path) => {
    const m = pieceAt(deck.slides[slide]?.pieces ?? [], path);
    return m != null && was.lines.has(anchors.get(m) ?? "");
  };
  return (v, f) => !ofLot(deck, f, models.get(v.anchor), stood);
}

/** The departures the folder did not show (`quiet`, by the piece's anchor) of a piece no save has changed since. */
export const stillUnshown =
  (quiet: Before["quiet"], was: Before | null, places: readonly PlaceClass[]): OnFlag =>
  (v, f) =>
    f.flag === "departs" &&
    !changedBy(v, was) &&
    (quiet.get(v.anchor) ?? []).some((l) => l.replace(` ${PUT_BACK}`, "") === departureWords(f.departure, places));
