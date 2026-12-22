// Geometry with groups and rotation: each piece's own frame mapped to the slide as an affine map. A member's own
// rotation and flips apply about its centre, then each enclosing group from the innermost: scale and offset from
// the group's child space, the group's flips about its centre, then its rotation about that centre. The inverse
// writes a member's move in its group's child space, so a member of a flipped group moves the way it was asked on
// the slide.
import { wholeEmu, type Box, type Emu } from "@agentic-office/types";
import { pieceAt } from "../pml/index.ts";
import type { PieceModel, SlideModel, Xfrm } from "../pml/index.ts";

/** x' = a·x + c·y + e, y' = b·x + d·y + f. */
export interface Affine {
  readonly a: number;
  readonly b: number;
  readonly c: number;
  readonly d: number;
  readonly e: number;
  readonly f: number;
}
export type Point = readonly [number, number];

export const IDENTITY: Affine = { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 };

export function apply(m: Affine, [x, y]: Point): Point {
  return [m.a * x + m.c * y + m.e, m.b * x + m.d * y + m.f];
}

/** outer after inner. */
export function compose(outer: Affine, inner: Affine): Affine {
  return {
    a: outer.a * inner.a + outer.c * inner.b,
    b: outer.b * inner.a + outer.d * inner.b,
    c: outer.a * inner.c + outer.c * inner.d,
    d: outer.b * inner.c + outer.d * inner.d,
    e: outer.a * inner.e + outer.c * inner.f + outer.e,
    f: outer.b * inner.e + outer.d * inner.f + outer.f,
  };
}

export function invert(m: Affine): Affine {
  const det = m.a * m.d - m.b * m.c;
  return {
    a: m.d / det,
    b: -m.b / det,
    c: -m.c / det,
    d: m.a / det,
    e: (m.c * m.f - m.d * m.e) / det,
    f: (m.b * m.e - m.a * m.f) / det,
  };
}

const translate = (x: number, y: number): Affine => ({ ...IDENTITY, e: x, f: y });
const scale = (sx: number, sy: number): Affine => ({ ...IDENTITY, a: sx, d: sy });

/** Clockwise by deg on a page whose y runs down, about c. */
function turnAbout(deg: number, [cx, cy]: Point): Affine {
  const r = (deg * Math.PI) / 180;
  const [cos, sin] = [Math.cos(r), Math.sin(r)];
  const turn: Affine = { a: cos, b: sin, c: -sin, d: cos, e: 0, f: 0 };
  return compose(translate(cx, cy), compose(turn, translate(-cx, -cy)));
}

function mirrorAbout(h: boolean, v: boolean, [cx, cy]: Point): Affine {
  return compose(translate(cx, cy), compose(scale(h ? -1 : 1, v ? -1 : 1), translate(-cx, -cy)));
}

/** Flips then rotation about the centre of the box (x, y, w, h), as a frame and a group both apply them. */
function placeAbout(x: number, y: number, w: number, h: number, g: Turn): Affine {
  const c: Point = [x + w / 2, y + h / 2];
  return compose(turnAbout(g.rot, c), mirrorAbout(g.flipH, g.flipV, c));
}

interface Turn {
  readonly rot: number;
  readonly flipH: boolean;
  readonly flipV: boolean;
}

/** A piece's own space, 0 at its top left, to the space it is placed in: its flips, its turn and its place. */
export const ownAffine = (x: Xfrm): Affine =>
  compose(placeAbout(x.x, x.y, x.cx, x.cy, x), translate(x.x, x.y));

/** A group's map from its child space to its parent's space. */
export function groupAffine(g: Xfrm): Affine {
  const ch = g.child ?? { x: g.x, y: g.y, cx: g.cx, cy: g.cy };
  const sx = ch.cx === 0 ? 1 : g.cx / ch.cx;
  const sy = ch.cy === 0 ? 1 : g.cy / ch.cy;
  const fit = compose(translate(g.x, g.y), compose(scale(sx, sy), translate(0 - ch.x, 0 - ch.y)));
  return compose(placeAbout(g.x, g.y, g.cx, g.cy, g), fit);
}

/** The groups' composed map, innermost first in the list: child space of the innermost to the slide. */
export function groupsAffine(groups: readonly Xfrm[]): Affine {
  return groups.reduce((m, g) => compose(groupAffine(g), m), IDENTITY);
}

export function boundsOf(points: readonly Point[]): Box {
  const xs = points.map((p) => p[0]);
  const ys = points.map((p) => p[1]);
  const x = wholeEmu(Math.min(...xs));
  const y = wholeEmu(Math.min(...ys));
  return {
    x,
    y,
    w: wholeEmu(wholeEmu(Math.max(...xs)) - x),
    h: wholeEmu(wholeEmu(Math.max(...ys)) - y),
  };
}

/** The slide's bounding box of the rectangle (x, y, w, h) of a frame's local space under m. */
export function mapBox(m: Affine, r: Box): Box {
  const corners: Point[] = [
    [r.x, r.y],
    [r.x + r.w, r.y],
    [r.x + r.w, r.y + r.h],
    [r.x, r.y + r.h],
  ];
  return boundsOf(corners.map((p) => apply(m, p)));
}

/** A piece's own frame: its size on the slide, and the map from its local space (0..w, 0..h) to the slide. */
export interface Frame {
  readonly w: Emu;
  readonly h: Emu;
  readonly toSlide: Affine;
  /** Some rotation on the way is not a multiple of 90 degrees: its box is the bounding box of a turned rectangle. */
  readonly turned: boolean;
}

const oddTurn = (deg: number): boolean => Math.abs(deg % 90) > 1e-9;

/** The enclosing groups' transforms of the piece at path, innermost first. */
export function groupsOf(slide: SlideModel, path: readonly number[]): Xfrm[] {
  const out: Xfrm[] = [];
  for (let k = 1; k < path.length; k++) {
    const g = pieceAt(slide.pieces, path.slice(0, k));
    if (g?.xfrm != null) out.unshift(g.xfrm);
  }
  return out;
}

/** The frame of a piece: its own xfrm inside its groups, or for an inherited place its box. */
export function frameOf(slide: SlideModel, path: readonly number[], piece: PieceModel): Frame {
  const groups = groupsOf(slide, path);
  const outer = groupsAffine(groups);
  const x = piece.xfrm;
  if (x === null) {
    const b = piece.box;
    return { w: b.w, h: b.h, toSlide: translate(b.x, b.y), turned: false };
  }
  const full = compose(outer, ownAffine(x));
  const len = ([u, v]: Point): number =>
    Math.hypot(full.a * u + full.c * v, full.b * u + full.d * v);
  const w = len([x.cx, 0]);
  const h = len([0, x.cy]);
  const toSlide = compose(full, scale(w === 0 ? 1 : x.cx / w, h === 0 ? 1 : x.cy / h));
  return { w: wholeEmu(w), h: wholeEmu(h), toSlide, turned: oddTurn(x.rot) || groups.some((g) => oddTurn(g.rot)) };
}

/** A member's new child-space offset for a move of (dx, dy) on the slide: the delta through the inverse map. */
export function memberMove(groups: readonly Xfrm[], own: Xfrm, dx: number, dy: number): Point {
  const m = groupsAffine(groups);
  const inv = invert({ ...m, e: 0, f: 0 });
  const [ux, uy] = apply(inv, [dx, dy]);
  return [Math.round(own.x + ux), Math.round(own.y + uy)];
}

/**
 * A member's child-space frame that puts its slide box at target; null when a group on the way is turned by other
 * than a multiple of 90 degrees, where a box is not a box after the map (`rotated_resize`).
 */
export function memberPlace(
  groups: readonly Xfrm[],
  own: Turn,
  target: Box,
): { readonly x: Emu; readonly y: Emu; readonly cx: Emu; readonly cy: Emu } | null {
  if (groups.some((g) => oddTurn(g.rot)) || oddTurn(own.rot)) return null;
  const b = mapBox(invert(groupsAffine(groups)), target);
  const quarter = Math.round(own.rot / 90) % 2 !== 0;
  const [cx, cy] = quarter ? [b.h, b.w] : [b.w, b.h];
  const [mx, my] = [b.x + b.w / 2, b.y + b.h / 2];
  return {
    x: wholeEmu(mx - cx / 2),
    y: wholeEmu(my - cy / 2),
    cx,
    cy,
  };
}

/** The slide box of a member whose own frame is (x, y, cx, cy) with its turn, inside groups listed innermost first. */
export function memberBox(groups: readonly Xfrm[], own: Xfrm): Box {
  const local = placeAbout(own.x, own.y, own.cx, own.cy, own);
  return mapBox(compose(groupsAffine(groups), local), { x: own.x, y: own.y, w: own.cx, h: own.cy });
}
