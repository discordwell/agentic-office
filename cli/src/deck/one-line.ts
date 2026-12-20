// What shows a line or a table cell that wraps where its siblings take one line on one line too: its box or its
// column wider, by the width the same fit that found the wrap lays it on one line at, with a little to spare, while the
// piece stays a quarter inch inside the slide's right edge (as drawn.ts names a piece near an edge). The ⚑ that names
// the wrap says it, and says the wrap may stay: the words are never the thing to change.
import type { PieceModel } from "@agentic-office/service/core/pml";

const IN = 914_400;
const HUNDREDTH = IN / 100;
/** A quarter inch: a piece widened to show a line whole keeps this far inside the slide's right edge. */
const NEAR = 228_600;
/** Room over the width the fit lays the words on one line at, for a drawing whose line breaks differ a little. */
const SPARE = IN / 10;
/** Widths a ⚑ names are rounded up to a twentieth of an inch. */
const STEP = IN / 20;
/** A width no slide reaches: words that take more than one line there break by their own paragraphs or breaks. */
const ANY = 100 * IN;

/**
 * The width that shows the words on one line, "no room" where none inside the slide's edge does, or null where ao does
 * not work one out.
 */
export type OneLine = number | "no room" | null;

/** The last words of every such ⚑: a wrap that may stay is no fault still to answer. */
export const MAY_STAY = "it may stay as it is";

/** Whether a connector among `pieces`, or inside a group of them, starts or ends at the piece with file id `id`. */
const joined = (pieces: readonly PieceModel[], id: number): boolean =>
  pieces.some(
    (x) => x.connector?.start === id || x.connector?.end === id || joined(x.children, id),
  );

/**
 * The width, in EMU, of a box now `now` wide whose `lines` at a width give one line, for piece `p` (the box's own
 * piece, or the table it is a cell of) on a slide of pieces `slide`, `cx` wide: the box's width grows by as much as the piece does.
 */
export function oneLineWidth(
  p: PieceModel,
  path: readonly number[],
  slide: readonly PieceModel[],
  cx: number,
  now: number,
  lines: (w: number) => number,
): OneLine {
  // A piece in a group or turned is placed in another frame than the slide's, and a save sizes no piece a connector
  // is joined to.
  if (path.length > 1 || p.rotation !== 0 || joined(slide, p.fileId) || lines(ANY) > 1) return null;
  const most = now + cx - NEAR - (p.box.x + p.box.w);
  if (most <= now || lines(most) > 1) return "no room";
  let [lo, hi] = [now, most];
  while (hi - lo > HUNDREDTH) {
    const mid = Math.floor((lo + hi) / 2);
    if (lines(mid) > 1) lo = mid;
    else hi = mid;
  }
  const w = Math.ceil((hi + SPARE) / STEP) * STEP;
  return w <= most ? w : "no room";
}

/**
 * A wrap ⚑'s answer: the fact that shows the words on one line, given the width it needs, or that a `piece` ("table",
 * "box") so wide reaches the slide's edge; and that the wrap may stay.
 */
export function stayOr(at: OneLine, piece: string, fact: (w: number) => string): string {
  if (at === null) return MAY_STAY;
  if (at === "no room")
    return `a ${piece} wide enough for one line reaches the slide's edge; ${MAY_STAY}`;
  return `${fact(at)} shows it on one line, or ${MAY_STAY}`;
}
