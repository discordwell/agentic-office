// Where a drawn shape fills its box, by what its geometry fills on a slide: words in the empty corner beside a wedge or
// a petal stand on what is behind it, not on it.
import { drawsAt, filledOf } from "../fit/outline.ts";
import { IDENTITY } from "../fit/geometry.ts";
import type { DrawnShape } from "./model.ts";

/** Whether a shape's own ground is at a point, seen or not; a line or an arc has none. */
export function isGroundAt({ at, geometry: g }: DrawnShape, x: number, y: number): boolean {
  if (g.kind === "line" || g.kind === "arc") return false;
  // The point is turned back about the shape's middle, where the shape is as it was before its turn.
  const r = (-at.turn * Math.PI) / 180;
  const [cx, cy] = [at.x + at.w / 2, at.y + at.h / 2];
  const [dx, dy] = [x - cx, y - cy];
  const [px, py] = [cx + dx * Math.cos(r) - dy * Math.sin(r), cy + dx * Math.sin(r) + dy * Math.cos(r)];
  if (px < at.x || px > at.x + at.w || py < at.y || py > at.y + at.h) return false;
  if (g.kind === "round") return true;
  const adj = g.kind === "preset" ? (g.adj ?? []) : [];
  const filled =
    g.kind === "path"
      ? filledOf({ geometry: "custom", ownPaths: { paths: [{ d: g.segments.flat().join(" ") }] } }, { x: 0, y: 0, w: at.w, h: at.h }, IDENTITY)
      : filledOf({ geometry: g.prst, adjusts: Object.fromEntries(adj.map((v, i) => [`adj${adj.length === 1 ? "" : i + 1}`, v * 100_000])) }, at, IDENTITY);
  return filled === null || drawsAt(filled, px, py);
}
