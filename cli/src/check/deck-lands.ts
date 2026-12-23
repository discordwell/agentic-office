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

/**
 * Whether the words of a text box that draws nothing else run past it and stay clear of all: a viewer sees no box, so
 * nothing is wrong there. A piece that holds the whole box, as a lane does, holds the words as well.
 */
export function runsUnseen(d: DrawnDeck, s: Slide, own: string): boolean {
  const path = s.at.get(own);
  const [p, , extent] = s.fit.all.find(([, at]) => at === path) ?? [];
  const words = extent?.text;
  if (p === undefined || extent === undefined || words == null || p.kind !== "text" || p.placeholder !== null || extent.opaque || (extent.ink !== null && extent.ink !== extent.extent)) return false;
  const { cx, cy } = d.deck.size;
  const holds = (a: Box, b: Box): boolean => b.x >= a.x && b.y >= a.y && b.x + b.w <= a.x + a.w && b.y + b.h <= a.y + a.h;
  const others = leaves(s.fit, []).filter((o) => o.model !== p && o.model.kind !== "connector" && !isBackground(o.extent, { cx, cy }));
  return holds({ x: 0 as Emu, y: 0 as Emu, w: cx, h: cy }, words) && others.every(({ extent: { extent: o } }) => o === null || !meet(words, o) || holds(o, words));
}

/** Whether what a piece draws, or a part of it, stands on the slide in another box and meets none of the others there that it is clear of now. */
export function roomFor({ cx, cy }: DrawnDeck["deck"]["size"], fit: Slide["fit"], path: readonly number[]): (from: Box, to: Box) => boolean {
  const ours = leaves(fit, path);
  const others = leaves(fit, []).filter((o) => !ours.some((q) => q.model === o.model) && !isBackground(o.extent, { cx, cy }));
  return (from, to) =>
    to.x >= 0 && to.y >= 0 && to.x + to.w <= cx && to.y + to.h <= cy && others.every(({ extent: o }) => o.extent === null || !meet(to, o.extent) || meet(from, o.extent));
}

/** Whether a piece moved by so much stands on none it is clear of now, and on the slide. */
export function landsClear(d: DrawnDeck, s: Slide, own: string, by: { readonly x: number; readonly y: number }): boolean {
  const path = s.at.get(own);
  if (path === undefined) return true;
  const has = roomFor(d.deck.size, s.fit, path);
  return leaves(s.fit, path).every(({ extent: { extent } }) => extent === null || has(extent, { ...extent, x: (extent.x + by.x) as Emu, y: (extent.y + by.y) as Emu }));
}
