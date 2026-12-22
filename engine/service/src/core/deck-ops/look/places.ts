// Where each piece of a slide stands before a batch and after it, a group's members after their group.
import { ownXfrm, type Stood } from "../../connect/index.ts";
import type { PieceModel, SlideModel, Xfrm } from "../../pml/index.ts";
import { anchorAt } from "./targets.ts";
import type { LookWork, PieceEdit } from "./work.ts";

/** A piece of a slide before the batch and after it. */
export interface Place {
  readonly piece: PieceModel;
  readonly path: readonly number[];
  readonly was: Stood;
  readonly now: Stood;
}

export const moved = (p: Place): boolean =>
  p.was.xfrm !== p.now.xfrm || p.was.groups.some((g, i) => g !== p.now.groups[i]);

export const editOf = (w: LookWork, slide: SlideModel, p: PieceModel): PieceEdit | undefined =>
  w.pieces.get(`${slide.part}|${p.src.token}`);

/** A piece's own transform once the batch is written; one given its layout's place back is at the box the op names. */
function xfrmNow(w: LookWork, slide: SlideModel, path: readonly number[], p: PieceModel, was: Xfrm): Xfrm {
  const to = editOf(w, slide, p)?.xfrm;
  if (to === undefined) return was;
  if (to !== "remove") return { ...was, ...to, ...to.turn, child: to.child ?? was.child };
  const anchor = anchorAt(w, slide, path);
  const after = w.facts.pieces.findLast((f) => f.anchor === anchor)?.after;
  return after == null ? was : { ...was, x: after.x, y: after.y, cx: after.w, cy: after.h, rot: 0, flipH: false, flipV: false };
}

export function placesOf(w: LookWork, slide: SlideModel): Place[] {
  const out: Place[] = [];
  const visit = (ps: readonly PieceModel[], up: readonly number[], was: readonly Xfrm[], now: readonly Xfrm[]): void =>
    ps.forEach((piece, i) => {
      const [path, own] = [[...up, i], ownXfrm(piece)];
      if (own === null) return;
      const to = xfrmNow(w, slide, path, piece, own);
      out.push({ piece, path, was: { piece, xfrm: own, groups: was }, now: { piece, xfrm: to, groups: now } });
      visit(piece.children, path, [own, ...was], [to, ...now]);
    });
  visit(slide.pieces, [], [], []);
  return out;
}
