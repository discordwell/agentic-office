// The places of a deck's layouts that took theirs from the master, and on which a script put one: it asks python-pptx
// for the left edge of each shape, is given the master's, and writes what it makes of that on the layout.
import { matchPlaceholder, type DeckModel, type PlaceholderModel } from "@agentic-office/service/core/pml";
import type { Box } from "@agentic-office/types";

export interface PutPlace {
  /** The layout it is on. */
  readonly on: string;
  readonly place: PlaceholderModel;
  readonly box: Box;
  /** The master's place for it as it is now. */
  readonly master: Box | null;
}

/** What to do about them. */
export const takeOut = (one: boolean): string => `Take the position that was put on ${one ? "it" : "each"} out again (its a:xfrm), so that it takes its place from the master, as it did: what is set on the master then holds for it too`;

export function putPlaces(was: DeckModel, now: DeckModel): PutPlace[] {
  const olds = new Map(was.masters.flatMap((m) => m.layouts.map((l) => [l.part, l] as const)));
  return now.masters.flatMap((m) =>
    m.layouts.flatMap((l) =>
      l.placeholders.flatMap((place): PutPlace[] => {
        const old = olds.get(l.part)?.placeholders.find((p) => p.type === place.type && p.idx === place.idx);
        if (old === undefined || old.box !== null || place.box === null) return [];
        return [{ on: String(l.part), place, box: place.box, master: matchPlaceholder(l, m, { type: place.type, idx: place.idx }).master?.box ?? null }];
      }),
    ),
  );
}
