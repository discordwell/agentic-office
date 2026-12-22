// A path that runs along a circle of the drawing, as PowerPoint's own arc, whose two ends a person drags: a ring's
// share over its whole ring. An arc on no circle drawn stays a freeform, as the arc's box is its whole circle's.
import type { Segment } from "../icons/index.ts";
import type { DrawnPart, DrawnShape, Area } from "./model.ts";

type Point = readonly [number, number];

/** How far off its circle an arc's points may stand, over the radius. */
const NEAR = 0.01;

const degrees = ([x, y]: Point, c: Point): number => ((Math.atan2(y - c[1], x - c[0]) * 180) / Math.PI + 360) % 360;

/** The points of a path that is one open run of curves: its start, and each curve's middle and end; null for another. */
function pointsAlong(segments: readonly Segment[]): Point[] | null {
  const [from, ...rest] = segments;
  if (from?.[0] !== "M" || rest.length === 0) return null;
  const out: Point[] = [[from[1], from[2]]];
  for (const s of rest) {
    const [x, y] = out.at(-1) ?? [0, 0];
    if (s[0] !== "C") return null;
    out.push([(x + 3 * s[1] + 3 * s[3] + s[5]) / 8, (y + 3 * s[2] + 3 * s[4] + s[6]) / 8], [s[5], s[6]]);
  }
  return out;
}

function arcOn(s: DrawnShape, circles: readonly Area[]): DrawnShape {
  if (s.geometry.kind !== "path" || s.fill !== null || s.stroke === null) return s;
  const points = pointsAlong(s.geometry.segments);
  if (points === null) return s;
  const on = circles.find((c) => {
    const r = c.w / 2;
    return points.every(([x, y]) => Math.abs(Math.hypot(x - c.x - r, y - c.y - r) - r) <= NEAR * r);
  });
  const [a, b, z] = [points[0], points[1], points.at(-1)];
  if (on === undefined || a === undefined || b === undefined || z === undefined) return s;
  const centre: Point = [on.x + on.w / 2, on.y + on.h / 2];
  const [first, next, last] = [degrees(a, centre), degrees(b, centre), degrees(z, centre)];
  const back = (next - first + 360) % 360 > 180;
  const [from, to] = back ? [last, first] : [first, last];
  const { heads } = s.stroke;
  const stroke = back ? { ...s.stroke, heads: { start: heads.end, end: heads.start } } : s.stroke;
  return { ...s, at: { ...on, turn: 0 }, geometry: { kind: "arc", from, to }, stroke };
}

/** The parts with every path along one of the circles an arc of it. */
export const arcsOn = (parts: readonly DrawnPart[], circles: readonly Area[]): DrawnPart[] =>
  parts.map((p) => {
    if (p.kind === "group") return { ...p, parts: arcsOn(p.parts, circles) };
    return p.kind === "shape" ? arcOn(p, circles) : p;
  });
