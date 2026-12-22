// Points taken from a piece's own space onto the slide and back into a connector's, through a piece's flips and turn
// and every group that holds it (core/fit's geometry), and the boxes round them.
import { apply, compose, groupsAffine, IDENTITY, invert, ownAffine, type Affine, type Point } from "../fit/geometry.ts";
import type { Xfrm } from "../pml/index.ts";

export type { Affine, Point };
export const put: typeof apply = apply;

export interface Rect {
  readonly l: number;
  readonly t: number;
  readonly r: number;
  readonly b: number;
}

/** The space of the members of the innermost of `groups` onto the slide. */
export const groupSpace: typeof groupsAffine = groupsAffine;

/** A piece's own space, its top left at 0, onto the slide. */
export const pieceSpace = (x: Xfrm, groups: readonly Xfrm[]): Affine => compose(groupsAffine(groups), ownAffine(x));

/** The slide back into the space `m` takes onto it; as it is where a group has no size to go back into. */
export const back = (m: Affine): Affine => (m.a * m.d === m.b * m.c ? IDENTITY : invert(m));

/** The box round points. */
export function around(points: readonly Point[]): Rect {
  const [xs, ys] = [points.map(([x]) => x), points.map(([, y]) => y)];
  return { l: Math.min(...xs), t: Math.min(...ys), r: Math.max(...xs), b: Math.max(...ys) };
}

/** The box a transform gives on the slide, which a piece's line shows. */
export function seenBox(x: Xfrm, groups: readonly Xfrm[]): Rect {
  const m = pieceSpace(x, groups);
  return around([put(m, [0, 0]), put(m, [x.cx, 0]), put(m, [x.cx, x.cy]), put(m, [0, x.cy])]);
}
