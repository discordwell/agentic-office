// How far a piece has to go to clear another that it stands within, or that stands within it: from its own edge to the
// other's, which is more than the length the two share.
import { wholeEmu, type Box, type Emu } from "@agentic-office/types";
import type { PieceExtent } from "../fit/index.ts";

type Side = "left" | "right" | "top" | "bottom";
interface Way {
  readonly side: Side;
  readonly by: number;
}

/** The room a text box keeps round its words, 0.05 in: words are set clear of an edge by as much. */
const INSET = 45_720;
/** A length told to a hundredth of an inch. */
const HUNDREDTH = 9_144;

/** The way across each edge of `other` that sets `own` clear of it. */
const waysOver = (own: Box, other: Box): readonly Way[] => [
  { side: "top", by: own.y + own.h - other.y },
  { side: "bottom", by: other.y + other.h - own.y },
  { side: "left", by: own.x + own.w - other.x },
  { side: "right", by: other.x + other.w - own.x },
];

/** The nearest edge and the way to it, where the front piece or the back one stands within the other there; else none. */
export function insideOf(front: PieceExtent, back: PieceExtent): { readonly inside?: { readonly side: Side; readonly by: Emu } } {
  const [a, b] = [front.extent, back.extent];
  if (a === null || b === null) return {};
  const boxed = waysOver(front.box, b);
  // The words clear the edge, and stand off it by the room their own box keeps, where it has any.
  const ways = waysOver(a, b).map(({ side, by }, i) => ({ side, by: Math.max(by, Math.min(boxed[i]?.by ?? by, by + INSET)), bare: by }));
  const nearest = ways.reduce((best, w) => (w.by < best.by ? w : best));
  const upright = nearest.side === "top" || nearest.side === "bottom";
  const shared = upright ? Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y) : Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x);
  return nearest.bare <= shared + HUNDREDTH ? {} : { inside: { side: nearest.side, by: wholeEmu(nearest.by) } };
}
