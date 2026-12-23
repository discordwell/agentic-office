// Whether a piece of a slide, moved by so much, stands on nothing that it is clear of now.
import type { Box, Emu } from "@agentic-office/types";
import { intersect, isBackground } from "@agentic-office/service/core/fit";
import type { DrawnDeck } from "../deck/drawn.ts";
import { leaves, type Slide } from "./drawn-slide.ts";

/** Pieces that meet by less than this, 0.03 in, are not seen to. */
const TOUCH = 27_432;

const meet = (a: Box, b: Box): boolean => {
  const i = intersect(a, b);
  return i !== null && i.w > TOUCH && i.h > TOUCH;
};

/** Whether a piece moved by so much stands on none it is clear of now, and on the slide. */
export function landsClear(d: DrawnDeck, s: Slide, own: string, by: { readonly x: number; readonly y: number }): boolean {
  const path = s.at.get(own);
  if (path === undefined) return true;
  const { cx, cy } = d.deck.size;
  const ours = leaves(s.fit, path);
  const others = leaves(s.fit, []).filter((o) => !ours.some((q) => q.model === o.model) && !isBackground(o.extent, { cx, cy }));
  return ours.every(({ extent: { extent } }) => {
    if (extent === null) return true;
    const to: Box = { ...extent, x: (extent.x + by.x) as Emu, y: (extent.y + by.y) as Emu };
    const on = to.x >= 0 && to.y >= 0 && to.x + to.w <= cx && to.y + to.h <= cy;
    return on && others.every(({ extent: o }) => o.extent === null || !meet(to, o.extent) || meet(extent, o.extent));
  });
}
