// A deck's slides as they are drawn, for the check: a piece by the anchor its folder names it by, the pieces a group is
// drawn as, and those a click brings in or takes away.
import type { PieceExtent } from "@agentic-office/service/core/fit";
import { comeByClicks, type PieceModel } from "@agentic-office/service/core/pml";
import type { DrawnDeck, SlideFit } from "../drawn.ts";

export interface Piece {
  readonly model: PieceModel;
  readonly extent: PieceExtent;
}

/** The pieces a group is drawn as, and any other piece itself. */
export const leaves = (sf: SlideFit, path: readonly number[]): Piece[] =>
  sf.all.flatMap(([model, at, extent]) =>
    extent !== undefined && model.kind !== "group" && path.every((x, k) => at[k] === x) ? [{ model, extent }] : [],
  );

export interface Slide {
  readonly fit: SlideFit;
  readonly at: ReadonlyMap<string, readonly number[]>;
  /** Whether pieces of it come or go by a click or in their own time. */
  readonly clicks: boolean;
}

export function slideOf(d: Pick<DrawnDeck, "doc" | "anchorOf">, fit: SlideFit): Slide {
  const at = new Map(fit.all.flatMap(([p, path]) => (d.anchorOf(p) === null ? [] : [[d.anchorOf(p) ?? "", path] as const])));
  return { fit, at, clicks: comeByClicks(d.doc, fit.slide) };
}

/** The slides by their anchors, `order` naming each in the deck's order; each read once. */
export function slidesOf(d: DrawnDeck, order: readonly string[]): (anchor: string) => Slide | null {
  const read = new Map<string, Slide>();
  return (anchor) => {
    const fit = d.fits[order.indexOf(anchor)] ?? null;
    if (fit !== null && !read.has(anchor)) read.set(anchor, slideOf(d, fit));
    return read.get(anchor) ?? null;
  };
}
