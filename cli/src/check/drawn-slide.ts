// A deck's slides as they are drawn, for the check: a piece by the anchor its folder names it by, the pieces a group is
// drawn as, and those a click brings in or takes away.
import { packageParts } from "@agentic-office/service/core";
import type { PieceExtent } from "@agentic-office/service/core/fit";
import type { PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import type { DrawnDeck, SlideFit } from "../deck/drawn.ts";

export interface Piece {
  readonly model: PieceModel;
  readonly extent: PieceExtent;
}

/** The pieces a group is drawn as, and any other piece itself. */
export const leaves = (sf: SlideFit, path: readonly number[]): Piece[] =>
  sf.all.flatMap(([model, at, extent]) =>
    extent !== undefined && model.kind !== "group" && path.every((x, k) => at[k] === x) ? [{ model, extent }] : [],
  );

/** The ids of the shapes that a click, or the slide's own time, brings in or takes away whole. */
function comers(d: DrawnDeck, slide: SlideModel): Set<number> {
  const text = packageParts(d.doc).find((p) => p.name === slide.part)?.xml?.text ?? "";
  return new Set(
    (slide.timing?.effects ?? [])
      .filter((e) => /\bpresetClass="(?:entr|exit)"/u.test(text.slice(e.node.from, e.node.to)))
      .flatMap((e) => e.targets.flatMap((t) => (t.paragraphs === null ? [t.spid] : []))),
  );
}

export interface Slide {
  readonly fit: SlideFit;
  readonly at: ReadonlyMap<string, readonly number[]>;
  /** Whether the piece at a path, or a group it is in, comes or goes. */
  readonly comes: (path: readonly number[]) => boolean;
}

function slideOf(d: DrawnDeck, fit: SlideFit): Slide {
  const ids = comers(d, fit.slide);
  const at = new Map(fit.all.flatMap(([p, path]) => (d.anchorOf(p) === null ? [] : [[d.anchorOf(p) ?? "", path] as const])));
  const comes = (path: readonly number[]): boolean =>
    fit.all.some(([p, q]) => ids.has(p.fileId) && q.length <= path.length && q.every((x, k) => path[k] === x));
  return { fit, at, comes };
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
