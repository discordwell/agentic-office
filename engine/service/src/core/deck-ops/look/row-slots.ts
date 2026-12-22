// Where new pieces go in a row (place-row.ts): each new piece stands after so many of the row's own, and what starts
// at or past its place moves on by a step for it, on the row's old scale. What is drawn across that place, a bar over
// two columns, grows by the step.
import type { Box } from "@agentic-office/types";
import type { Item } from "./place.ts";

export type Axis = "x" | "y";
// Inferred: a step, a size or a span's edge placed by hand is off by up to a point.
export const TOL = 12_700;
export const near = (p: number, q: number): boolean => Math.abs(p - q) <= TOL;
export const lead = (a: Axis, b: Box): number => (a === "x" ? b.x : b.y);
export const len = (a: Axis, b: Box): number => (a === "x" ? b.w : b.h);
export const across = (a: Axis, b: Box): number => (a === "x" ? b.y : b.x);
export const deep = (a: Axis, b: Box): number => (a === "x" ? b.h : b.w);

/** A piece of a row, and its start along the row's line. */
export interface Stand {
  readonly i: Item;
  readonly at: number;
}
/** A row's step, and the start of what stands after each new piece, in order; Infinity for one at the row's end. */
export interface Slots {
  readonly step: number;
  readonly holes: readonly number[];
}
/** How far a piece moves on for the new ones, and how much longer it gets. */
export interface Room {
  readonly by: number;
  readonly longer: number;
}

/** The slots of new pieces that stand after so many of `order` each. */
export const slotsOf = (order: readonly Stand[], step: number, before: readonly number[]): Slots => ({
  step,
  holes: before.map((n) => order[n]?.at ?? Number.POSITIVE_INFINITY),
});

/** The room that what lies from `at` for `length` makes. */
export function makesRoom(s: Slots, at: number, length: number): Room {
  const moved = s.holes.filter((h) => at >= h - TOL).length;
  const over = s.holes.filter((h) => at < h - TOL && at + length > h + TOL).length;
  return { by: moved * s.step, longer: over * s.step };
}

/** The piece each copy is of, and where it starts: a step after what stands before its place. */
export function copiesAt(s: Slots, order: readonly Stand[]): Stand[] {
  return s.holes.flatMap((h, r) => {
    const last = order.filter((o) => o.at < h - TOL).at(-1);
    const first = order[0];
    if (last !== undefined) return [{ i: last.i, at: last.at + (r + 1) * s.step }];
    return first === undefined ? [] : [{ i: first.i, at: first.at + r * s.step }];
  });
}
