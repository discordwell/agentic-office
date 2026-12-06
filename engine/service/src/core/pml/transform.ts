// A piece's box on the slide: its own rotation and flips about its own centre, then each enclosing
// group from the innermost: scale and offset from the group's child space, the group's flips about its centre,
// then its rotation about that centre. The box is the bounding box of the result.
import type { Box, Emu } from "@agentic-office/types";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { Xfrm } from "./model.ts";
import { A, attr, bool, int, kid } from "./xml.ts";

type Point = readonly [number, number];

function corners(b: { x: number; y: number; w: number; h: number }): Point[] {
  return [
    [b.x, b.y],
    [b.x + b.w, b.y],
    [b.x + b.w, b.y + b.h],
    [b.x, b.y + b.h],
  ];
}

/** Clockwise by deg on a page whose y runs down, about c. */
function turn(points: readonly Point[], deg: number, c: Point): Point[] {
  if (deg % 360 === 0) return [...points];
  const r = (deg * Math.PI) / 180;
  const [cos, sin] = [Math.cos(r), Math.sin(r)];
  return points.map(([x, y]) => {
    const [dx, dy] = [x - c[0], y - c[1]];
    return [c[0] + dx * cos - dy * sin, c[1] + dx * sin + dy * cos];
  });
}

function mirror(points: readonly Point[], h: boolean, v: boolean, c: Point): Point[] {
  return points.map(([x, y]) => [h ? 2 * c[0] - x : x, v ? 2 * c[1] - y : y]);
}

function bounds(points: readonly Point[]): Box {
  const xs = points.map((p) => p[0]);
  const ys = points.map((p) => p[1]);
  const x = Math.round(Math.min(...xs));
  const y = Math.round(Math.min(...ys));
  return {
    x: x as Emu,
    y: y as Emu,
    w: (Math.round(Math.max(...xs)) - x) as Emu,
    h: (Math.round(Math.max(...ys)) - y) as Emu,
  };
}

const centre = (b: { x: number; y: number; w: number; h: number }): Point => [
  b.x + b.w / 2,
  b.y + b.h / 2,
];

/** The bounding box on the slide of a box with its rotation and flips, inside groups listed innermost first. */
export function slideBox(
  own: { readonly box: Box; readonly rot: number },
  groups: readonly Xfrm[],
): Box {
  let points = turn(corners(own.box), own.rot, centre(own.box));
  for (const g of groups) {
    const ch = g.child ?? { x: g.x, y: g.y, cx: g.cx, cy: g.cy };
    const sx = ch.cx === 0 ? 1 : g.cx / ch.cx;
    const sy = ch.cy === 0 ? 1 : g.cy / ch.cy;
    points = points.map(([x, y]) => [g.x + (x - ch.x) * sx, g.y + (y - ch.y) * sy]);
    const c = centre({ x: g.x, y: g.y, w: g.cx, h: g.cy });
    points = turn(mirror(points, g.flipH, g.flipV, c), g.rot, c);
  }
  return bounds(points);
}

/** a:xfrm, or a graphic frame's p:xfrm: a:off, a:ext, rot in 60,000ths of a degree, flips; a group's a:chOff, a:chExt. */
export function readXfrm(t: XmlTokens, el: number | undefined): Xfrm | null {
  if (el === undefined) return null;
  const off = kid(t, el, "off", A);
  const ext = kid(t, el, "ext", A);
  const n = (e: number | undefined, name: string): Emu =>
    (int(e === undefined ? undefined : attr(t, e, name)) ?? 0) as Emu;
  const chOff = kid(t, el, "chOff", A);
  const chExt = kid(t, el, "chExt", A);
  return {
    x: n(off, "x"),
    y: n(off, "y"),
    cx: n(ext, "cx"),
    cy: n(ext, "cy"),
    rot: (int(attr(t, el, "rot")) ?? 0) / 60_000,
    flipH: bool(attr(t, el, "flipH"), false),
    flipV: bool(attr(t, el, "flipV"), false),
    child:
      chOff === undefined && chExt === undefined
        ? null
        : { x: n(chOff, "x"), y: n(chOff, "y"), cx: n(chExt, "cx"), cy: n(chExt, "cy") },
  };
}

export function boxOf(x: Xfrm): Box {
  return { x: x.x, y: x.y, w: x.cx, h: x.cy };
}
