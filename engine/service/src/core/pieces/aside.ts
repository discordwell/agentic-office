// A lone picture in its content area: a top-level picture with no other content beside it, only text above or under
// it such as its caption. Its area is its placeholder's place on the layout, else the master's content area.
// deck.place and deck.picture centre such a picture across its area when they size it; a read flags one that leaves
// more than a third of the area's width bare on one side, such as the right half of the slide.
import type { Box, Emu } from "@agentic-office/types";
import {
  layoutOf,
  masterOf,
  matchPlaceholder,
  type DeckModel,
  type PieceModel,
  type SlideModel,
} from "../pml/index.ts";
import { inheritedBox } from "../pml/match.ts";
import { isContent, type LookFlag } from "./look.ts";

/** 0.1 in: a picture this close to the middle of its area is centred in it. */
const NEAR = 91_440;

/** The content area a piece sits in: its placeholder's place on the layout or master, else the master's body box. */
export function areaOf(deck: DeckModel, slide: SlideModel, piece: PieceModel): Box | null {
  const master = masterOf(deck, slide);
  const ph = piece.placeholder;
  const own =
    ph === null
      ? null
      : (inheritedBox(matchPlaceholder(layoutOf(deck, slide), master, ph))?.box ?? null);
  return own ?? master?.placeholders.find((p) => p.type === "body")?.box ?? null;
}

/** Another piece beside `box`: sharing some of its height, wholly to its left or right. A caption under it is not. */
const besideOf = (p: PieceModel, box: Box): boolean =>
  p.box.y < box.y + box.h &&
  p.box.y + p.box.h > box.y &&
  (p.box.x + p.box.w <= box.x || p.box.x >= box.x + box.w);

/**
 * The area of the top-level picture at `index` when it would stand alone there at `box`: no other content beside it on
 * the slide, and it is narrower than the area. Null otherwise.
 */
export function loneArea(deck: DeckModel, slide: SlideModel, index: number, box: Box): Box | null {
  const pic = slide.pieces[index];
  if (pic?.kind !== "picture" || pic.hidden) return null;
  const beside = slide.pieces.some((p, i) => i !== index && isContent(p) && besideOf(p, box));
  const area = beside ? null : areaOf(deck, slide, pic);
  return area !== null && box.w < area.w ? area : null;
}

/** The left edge that centres a box `w` wide across `area`. */
export const centredX = (area: Box, w: number): Emu => Math.round(area.x + (area.w - w) / 2) as Emu;

/** The first lone picture on the slide that is off its area's middle and leaves a third of the area bare on a side. */
export function pictureAside(
  deck: DeckModel,
  slide: SlideModel,
): { readonly index: number; readonly flag: LookFlag } | null {
  for (const [index, p] of slide.pieces.entries()) {
    const area = loneArea(deck, slide, index, p.box);
    if (area === null) continue;
    const left = p.box.x - area.x;
    const right = area.x + area.w - (p.box.x + p.box.w);
    if (Math.abs(left - right) <= NEAR || Math.max(left, right) * 3 <= area.w) continue;
    return {
      index,
      flag: {
        flag: "picture_aside",
        side: right > left ? "right" : "left",
        empty: Math.round(Math.max(left, right)) as Emu,
        centred: centredX(area, p.box.w),
      },
    };
  }
  return null;
}
