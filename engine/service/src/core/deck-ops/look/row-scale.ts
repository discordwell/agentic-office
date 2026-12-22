// A row drawn in to its span once it has made room for its new pieces (place-row.ts): along its line a point p goes to
// start + (p - start) * share and a length l to l * share. A picture, a table, a piece turned off a right angle and a
// dot, a piece as wide as high that the new step has room for, keep their size and move by their centre; a line's end
// beside one of them keeps its distance from it.
import { forward, placedAt, sizedTo, turnedOff90, type Own, type Placed } from "./frame.ts";
import { across, deep, lead, len, near, TOL, type Axis } from "./row-slots.ts";

/** Something of the row, or beside it, as it lies along the row's line with the room made. */
export interface Lying {
  readonly placed: Placed;
  readonly kind: string;
  /** A piece of the row itself or a copy of one. */
  readonly own: boolean;
  readonly at: number;
  readonly length: number;
}
export interface Scale {
  readonly axis: Axis;
  /** The point that stays, the row's start, or the middle of its first piece where its pieces keep their size. */
  readonly start: number;
  readonly share: number;
  /** The row's step on the new scale. */
  readonly step: number;
  /** The row's own pieces are dots and keep their size. */
  readonly dots: boolean;
}
// Chosen: how near a line's end lies to the dot it leads to, a quarter of an inch.
const BESIDE = 228_600;

/** Whether a piece keeps its size whatever the row's scale. */
export const keeps = (kind: string, p: Placed): boolean =>
  kind === "picture" || kind === "table" || turnedOff90(p);

function stays(s: Scale, x: Lying): boolean {
  if (keeps(x.kind, x.placed)) return true;
  if (x.own) return s.dots;
  const b = forward(x.placed);
  return near(len(s.axis, b), deep(s.axis, b)) && len(s.axis, b) > TOL && len(s.axis, b) <= s.step / 2;
}

const middle = (x: Lying): number => x.at + x.length / 2;

/** Each of `all` on the new scale: its own values, and whether its length changed. */
export function drawnIn(s: Scale, all: readonly Lying[]): { readonly own: Own; readonly resized: boolean }[] {
  const to = (v: number): number => s.start + (v - s.start) * s.share;
  const dots = all.filter((x) => stays(s, x));
  /** Where a line's end at `v` goes: with the dot that lies past it, on its line. */
  const end = (line: Lying, v: number, past: (d: Lying) => number): number => {
    const y = across(s.axis, forward(line.placed));
    const dot = dots.find((d) => {
      const b = forward(d.placed);
      const on = y >= across(s.axis, b) - TOL && y <= across(s.axis, b) + deep(s.axis, b) + TOL;
      return on && past(d) >= -TOL && past(d) <= BESIDE;
    });
    return dot === undefined ? to(v) : to(middle(dot)) + v - middle(dot);
  };
  const along = (x: Lying): readonly [number, number] => {
    if (dots.includes(x)) return [to(middle(x)) - x.length / 2, x.length];
    const plain = [to(x.at), x.length * s.share] as const;
    if (x.kind !== "connector") return plain;
    const from = end(x, x.at, (d) => x.at - d.at - d.length);
    const till = end(x, x.at + x.length, (d) => d.at - x.at - x.length);
    return till > from ? [from, till - from] : plain;
  };
  return all.map((x) => {
    const b = forward(x.placed);
    const [at, length] = along(x).map(Math.round) as [number, number];
    const across0 = across(s.axis, b);
    const same = length === len(s.axis, b);
    const sized: Placed = same
      ? x.placed
      : { ...x.placed, own: sizedTo(x.placed, s.axis === "x" ? length : b.w, s.axis === "x" ? b.h : length) };
    const own = placedAt(sized, s.axis === "x" ? at : across0, s.axis === "x" ? across0 : at);
    return { own, resized: !same };
  });
}

/** Where a piece lies along the row's line. */
export const spanOf = (a: Axis, p: Placed): { readonly at: number; readonly length: number } => ({
  at: lead(a, forward(p)),
  length: len(a, forward(p)),
});
