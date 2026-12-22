// The line to remember under a table, a layout's takeaway: it stands a quarter of an inch under the table's foot, as
// high as the table leaves it (deck-write/table/follow.ts). That is its place there, whatever the layout's is.
import { placeholderName, type DeckModel, type PieceModel, type SlideModel } from "../pml/index.ts";

const IN = 914_400;
/** Between a table's foot and the takeaway under it. */
export const UNDER_TABLE: number = IN / 4;
/** Off it by less than this, it stands there. */
export const SEEN: number = IN / 50;

export const isTakeaway = (deck: DeckModel, slide: SlideModel, p: PieceModel): boolean =>
  p.placeholder !== null && placeholderName(deck, slide, p) === "takeaway";

/** Whether the piece is a takeaway the slide itself places right under one of its tables. */
export const underTable = (deck: DeckModel, slide: SlideModel, p: PieceModel): boolean =>
  p.boxFrom === "slide" &&
  isTakeaway(deck, slide, p) &&
  slide.pieces.some((t) => t.table !== null && Math.abs(p.box.y - t.box.y - t.box.h - UNDER_TABLE) <= SEEN);
