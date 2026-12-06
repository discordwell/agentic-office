// Where a piece sits: a placeholder with no a:xfrm takes its matched layout placeholder's box, and that one the
// master's; a graphic frame always has its own. A group member's box is mapped through each enclosing group, innermost
// first: from the group's child space by scale and offset, then mirrored about the group's centre by its flips, then
// turned about that centre by its rot. The member's own rot turns it first, about its own centre. The box on the slide
// is the bounding box of the result.
import type { DeckRead, PieceRead, SlideRead, XfrmRead } from "../reader/index.ts";
import { groupsAt, layoutMatch, layoutOf, masterMatch, masterOf, pieceAt } from "./chain.ts";

export interface GBox {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}
export interface EffectiveBox {
  readonly box: GBox | null;
  readonly from: "slide" | "layout" | "master" | "none";
  /** Turned by other than a multiple of 90 degrees, by its own rot or a group's: its box is the bounding box. */
  readonly turned: boolean;
}

type Point = readonly [number, number];

function turn(points: readonly Point[], cx: number, cy: number, deg: number): Point[] {
  if (deg % 360 === 0) return [...points];
  const t = (deg * Math.PI) / 180;
  const [c, s] = [Math.cos(t), Math.sin(t)];
  return points.map(([x, y]) => [
    cx + (x - cx) * c - (y - cy) * s,
    cy + (x - cx) * s + (y - cy) * c,
  ]);
}

const corners = (x: number, y: number, w: number, h: number): Point[] => [
  [x, y],
  [x + w, y],
  [x + w, y + h],
  [x, y + h],
];

function throughGroup(points: readonly Point[], g: XfrmRead): Point[] {
  const ch = g.child ?? { x: g.x, y: g.y, cx: g.cx, cy: g.cy };
  const sx = ch.cx === 0 ? 1 : g.cx / ch.cx;
  const sy = ch.cy === 0 ? 1 : g.cy / ch.cy;
  const cx = g.x + g.cx / 2;
  const cy = g.y + g.cy / 2;
  const mapped = points.map(([x, y]): Point => {
    const mx = g.x + (x - ch.x) * sx;
    const my = g.y + (y - ch.y) * sy;
    return [g.flipH ? 2 * cx - mx : mx, g.flipV ? 2 * cy - my : my];
  });
  return turn(mapped, cx, cy, g.rot);
}

function bounds(points: readonly Point[]): GBox {
  const xs = points.map((p) => p[0]);
  const ys = points.map((p) => p[1]);
  const x = Math.min(...xs);
  const y = Math.min(...ys);
  return { x, y, w: Math.max(...xs) - x, h: Math.max(...ys) - y };
}

const quarter = (deg: number): boolean => Math.abs(deg % 90) < 1e-9;

/** A rectangle in the innermost group's child space, carried onto the slide through `groups` (outermost first). */
export function toSlide(
  own: XfrmRead,
  groups: readonly XfrmRead[],
): { box: GBox; turned: boolean } {
  let pts = turn(
    corners(own.x, own.y, own.cx, own.cy),
    own.x + own.cx / 2,
    own.y + own.cy / 2,
    own.rot,
  );
  for (const g of [...groups].reverse()) pts = throughGroup(pts, g);
  return { box: bounds(pts), turned: !quarter(own.rot) || groups.some((g) => !quarter(g.rot)) };
}

function inherited(
  deck: DeckRead,
  slide: SlideRead,
  piece: PieceRead,
): { xfrm: XfrmRead; from: "layout" | "master" } | null {
  const ph = piece.placeholder;
  if (ph === null || piece.element === "graphicFrame") return null;
  const lay = layoutMatch(layoutOf(deck, slide), ph);
  if (lay?.xfrm !== null && lay?.xfrm !== undefined) return { xfrm: lay.xfrm, from: "layout" };
  const mph = masterMatch(masterOf(deck, slide), lay?.placeholder?.type ?? ph.type);
  return mph?.xfrm === null || mph?.xfrm === undefined ? null : { xfrm: mph.xfrm, from: "master" };
}

/** The piece at `path` on the slide, after inheritance and every enclosing group's transform. */
export function effectiveBox(
  deck: DeckRead,
  slide: SlideRead,
  path: readonly number[],
): EffectiveBox {
  const piece = pieceAt(slide.pieces, path);
  if (piece === undefined) return { box: null, from: "none", turned: false };
  const groups = groupsAt(slide.pieces, path).flatMap((g) => (g.xfrm === null ? [] : [g.xfrm]));
  if (piece.xfrm !== null) return { ...toSlide(piece.xfrm, groups), from: "slide" };
  const up = inherited(deck, slide, piece);
  if (up === null) return { box: null, from: "none", turned: false };
  return { ...toSlide(up.xfrm, groups), from: up.from };
}
