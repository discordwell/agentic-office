// A picture drawn wider or taller than its image is: a script gave it a width and a height of its own, or put another
// image in the frame of one that had another shape. A viewer sees a face or a mark pulled out of shape. Silent for one
// that the old deck draws as much out of shape anywhere, which is its owner's.
import type { DeckRead, Finding } from "@agentic-office/service/ao/check";
import { stretched } from "@agentic-office/service/core/pieces";
import { cropWords, type PieceModel, type SlideModel } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";

/** From this many times on, a viewer sees it. */
const SEEN = 1.1;
/** Two such pictures are the same fault where their figures differ by less. */
const SAME = 0.03;
const EMU = 914_400;

interface Pulled {
  readonly slide: number;
  readonly piece: PieceModel;
  readonly flag: ReturnType<typeof stretched>[number];
}

function pulledOn(s: SlideModel, slide: number, pieces: readonly PieceModel[], base: readonly number[] = []): Pulled[] {
  return pieces.flatMap((piece, i) => {
    const path = [...base, i];
    const own = piece.hidden ? [] : stretched(s, path, piece).filter((f) => f.by >= SEEN);
    return [...own.map((flag) => ({ slide, piece, flag })), ...pulledOn(s, slide, piece.children, path)];
  });
}
const pulledIn = ({ deck }: DeckRead): Pulled[] => deck.slides.flatMap((s, i) => pulledOn(s, i + 1, s.pieces));

/** Whether the old deck drew a picture as much out of shape, or the same image more so. */
const isAsWas = ({ piece, flag }: Pulled, { piece: old, flag: was }: Pulled): boolean =>
  was.wide === flag.wide && (Math.abs(was.by - flag.by) < SAME || (was.by > flag.by && JSON.stringify(old.picture?.pixels) === JSON.stringify(piece.picture?.pixels)));

const inch = (emu: number): string => (emu / EMU).toFixed(2);

function mendOf({ piece: { box }, flag }: Pulled): string {
  const crop = flag.crop === undefined ? null : cropWords(flag.crop);
  const [side, kept] = flag.wide ? ["wide", `its height of ${inch(box.h)} in`] : ["high", `its width of ${inch(box.w)} in`];
  const fits = flag.fits === undefined ? null : `make it ${inch(flag.fits)} in ${side} at ${kept}`;
  const ways = [fits, crop === null ? null : `${crop.replace("crop", "crop it")} to keep its place`].filter((w) => w !== null).join(", or ");
  return ways === "" ? "Give it the proportions of its image" : ways.charAt(0).toUpperCase() + ways.slice(1);
}

export function stretchedPictures({ was, now }: DeckLook): Finding[] {
  const all = pulledIn(now);
  const had = was === null || all.length === 0 ? [] : pulledIn(was);
  return all
    .filter((p) => !had.some((h) => isAsWas(p, h)))
    .map((p) => ({
      ...{ key: `stretched ${p.slide} ${p.piece.name}`, at: `slide ${p.slide}, the picture${p.piece.name === "" ? "" : ` "${p.piece.name}"`}`, rank: 2 },
      seen: `it is drawn ${p.flag.by.toFixed(2)} times as ${p.flag.wide ? "wide" : "high"} as its image is`,
      fix: mendOf(p),
    }));
}
