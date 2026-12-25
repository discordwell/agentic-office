// The places a deck leaves empty for others to fill, as a pattern for a year's reports does. One that the deck as it
// was left empty too, or a deck that lay there when the request came, is meant to stay so, on every slide made from it.
import type { Box } from "@agentic-office/types";
import { every, type DeckRead } from "@agentic-office/service/ao/check";
import { hasText } from "@agentic-office/service/core/fit";
import type { PieceModel } from "@agentic-office/service/core/pml";
import type { StillFault } from "../still-faults.ts";
import type { DeckLaid } from "./deck-laid.ts";
import { once } from "./parts.ts";

const EMPTY = />empty placeholder$/u;
export const isEmptyPlace = (f: StillFault): boolean => EMPTY.test(f.key);
/** Places nearer than this, 0.1 in, are one: a program that saves a deck again writes sizes of its own. */
const NEAR = 91_440;

const isNear = (a: Box, b: Box): boolean => (["x", "y", "w", "h"] as const).every((k) => Math.abs(a[k] - b[k]) < NEAR);
const isSame = (a: PieceModel, b: PieceModel): boolean => a.placeholder?.type === b.placeholder?.type && isNear(a.box, b.box);

const emptyIn = ({ deck }: DeckRead): PieceModel[] =>
  deck.slides.flatMap((s) => every(s.pieces)).filter((p) => p.placeholder !== null && p.kind === "text" && !hasText(p.text));

/** Whether a fault is a place that one of `olds` leaves empty too, each of which is read only where those before it do not. */
export function leftToFill({ drawn: { now } }: DeckLaid, olds: readonly (() => DeckRead | null)[]): (f: StillFault) => boolean {
  const kept = olds.map((read) =>
    once(() => {
      const old = read();
      return old === null ? [] : emptyIn(old);
    }),
  );
  const pieces = now?.deck.slides.flatMap((s) => every(s.pieces)) ?? [];
  return (f) => {
    const place = isEmptyPlace(f) ? pieces.find((p) => now?.anchorOf(p) === f.key.replace(EMPTY, "")) : undefined;
    return place !== undefined && kept.some((places) => places().some((p) => isSame(p, place)));
  };
}
