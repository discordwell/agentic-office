// The way a connector that joins nothing runs, which its box does not say: one drawn to the right and down says
// nothing, as PowerPoint draws one unasked; an arrow says where it points otherwise, `points left`, `points up and
// left`, and a slanted line with no one way, `rising`, that it goes up to the right.
import type { InchBox } from "@agentic-office/service/ao/deck";

type Point = readonly [number, number];

/** Whether a line runs left and whether it runs up, in the way its arrowhead points. */
export interface Way {
  readonly left: boolean;
  readonly up: boolean;
}

export const IS_WAY: RegExp = /^(?:points (?:up|down|left|right)\b|rising$)/u;

/** The way a line's facts give it: right and down with none. */
export function wayAsked(facts: readonly string[]): Way {
  const said = facts.find((f) => IS_WAY.test(f)) ?? "";
  return { left: /\bleft\b/u.test(said), up: /\bup\b|^rising$/u.test(said) };
}

/** Less than this, in EMU, is no slant: a line shows its box to a hundredth of an inch. */
const LEVEL = 4_572;

/** The fact that says a line's way from its first point to its last; `headed`: it points one way. */
export function wayShown([ax, ay]: Point, [bx, by]: Point, headed: boolean): string[] {
  const [dx, dy] = [bx - ax, by - ay].map((d) => (Math.abs(d) < LEVEL ? 0 : d));
  if (dx === undefined || dy === undefined) return [];
  if (!headed) return dx * dy < 0 ? ["rising"] : [];
  if (dx >= 0 && dy >= 0) return [];
  return [`points ${[dy === 0 ? "" : dy < 0 ? "up" : "down", dx === 0 ? "" : dx < 0 ? "left" : "right"].filter((s) => s !== "").join(" and ")}`];
}

/** The two points a line runs between in its box, one that is level or upright but for a hair straightened. */
export function pointsIn(b: InchBox, way: Way): { readonly from: { x: number; y: number }; readonly to: { x: number; y: number } } {
  const hair = (side: number, along: number): number => (side <= 0.05 && along >= 20 * side ? 0 : side);
  const [w, h] = [hair(b.w, b.h), hair(b.h, b.w)];
  const [x, y] = [
    [b.x, b.x + w],
    [b.y, b.y + h],
  ] as const;
  return {
    from: { x: way.left ? x[1] : x[0], y: way.up ? y[1] : y[0] },
    to: { x: way.left ? x[0] : x[1], y: way.up ? y[0] : y[1] },
  };
}
