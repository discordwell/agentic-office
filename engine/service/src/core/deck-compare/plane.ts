// How a group counts places: its members lie in a count of its own, which its off, ext, chOff and chExt lay onto the
// slide. PowerPoint draws a group's frame anew round its members as they change, count and all, so the frame says
// nothing of what a hand did, and the way the count lies on the slide does.
import type { PieceModel } from "../pml/index.ts";
import type { Xfrm } from "../pml/model.ts";
import type { PieceAt } from "./pair-pieces.ts";

/** A piece's place as its own group counts it, whatever states it. */
export const ownPlace = (p: PieceModel): Xfrm => p.xfrm ?? { x: p.box.x, y: p.box.y, cx: p.box.w, cy: p.box.h, rot: 0, flipH: false, flipV: false, child: null };

/** From a group's count to that of what holds it: x there is `x` + `kx` times x here. */
export interface Plane {
  readonly x: number;
  readonly y: number;
  readonly kx: number;
  readonly ky: number;
}
export function innerPlane(x: Xfrm): Plane {
  const c = x.child ?? { x: x.x, y: x.y, cx: x.cx, cy: x.cy };
  const [kx, ky] = [c.cx === 0 ? 1 : x.cx / c.cx, c.cy === 0 ? 1 : x.cy / c.cy];
  return { x: x.x - kx * c.x, y: x.y - ky * c.y, kx, ky };
}
/** From a group's own count to the slide's. */
export function planeOf(p: PieceAt | null): Plane {
  if (p === null) return { x: 0, y: 0, kx: 1, ky: 1 };
  const [up, own] = [planeOf(p.parent), innerPlane(ownPlace(p.piece))];
  return { x: up.x + up.kx * own.x, y: up.y + up.ky * own.y, kx: up.kx * own.kx, ky: up.ky * own.ky };
}

/** Whether two groups lay the same members to the same places, seen at the corners of the first one's count. */
export function samePlane(a: PieceModel, b: PieceModel, by: number): boolean {
  const [x, y] = [ownPlace(a), ownPlace(b)];
  const [p, q] = [innerPlane(x), innerPlane(y)];
  const c = x.child ?? { x: x.x, y: x.y, cx: x.cx, cy: x.cy };
  const near = (m: number, n: number): boolean => Math.abs(m - n) <= by;
  return [0, 1].every((k) => near(p.x + p.kx * (c.x + k * c.cx), q.x + q.kx * (c.x + k * c.cx)) && near(p.y + p.ky * (c.y + k * c.cy), q.y + q.ky * (c.y + k * c.cy)));
}
