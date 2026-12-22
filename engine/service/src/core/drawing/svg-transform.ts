// Where an element's own coordinates stand in the drawing's: its `transform` list as one map, and a box under it as the
// box and turn a native shape has; null where it is skewed, which no box and turn give.
import { apply, compose, IDENTITY, type Affine } from "../fit/geometry.ts";
import type { Place, Area } from "./model.ts";

const STEP = /(matrix|translate|scale|rotate|skewX|skewY)\s*\(([^)]*)\)/gu;

const turned = (deg: number): Affine => {
  const r = (deg * Math.PI) / 180;
  return { a: Math.cos(r), b: Math.sin(r), c: -Math.sin(r), d: Math.cos(r), e: 0, f: 0 };
};
export const moved = (x: number, y: number): Affine => ({ ...IDENTITY, e: x, f: y });

function stepOf(name: string, n: readonly number[]): Affine {
  const [p = 0, q = 0, r = 0] = n;
  switch (name) {
    case "matrix": {
      const [a = 1, b = 0, c = 0, d = 1, e = 0, f = 0] = n;
      return { a, b, c, d, e, f };
    }
    case "translate":
      return moved(p, q);
    case "scale":
      return { ...IDENTITY, a: n[0] ?? 1, d: n[1] ?? n[0] ?? 1 };
    case "rotate":
      return compose(moved(q, r), compose(turned(p), moved(-q, -r)));
    case "skewX":
      return { ...IDENTITY, c: Math.tan((p * Math.PI) / 180) };
    default:
      return { ...IDENTITY, b: Math.tan((p * Math.PI) / 180) };
  }
}

/** Where a drawing's own area, its `viewBox`, stands in a box: whole, as large as goes in, by `preserveAspectRatio`. */
export function fitted(view: Area, box: Area, aspect: string | undefined): Affine {
  const [sx, sy] = [box.w / view.w, box.h / view.h];
  const [, x = "Mid", y = "Mid", slice] = /^x(Min|Mid|Max)Y(Min|Mid|Max)\s*(slice)?/u.exec(aspect ?? "") ?? [];
  const k = slice === undefined ? Math.min(sx, sy) : Math.max(sx, sy);
  const [a, d] = aspect?.startsWith("none") === true ? [sx, sy] : [k, k];
  const at = (end: string, room: number): number => (end === "Min" ? 0 : end === "Mid" ? room / 2 : room);
  const [e, f] = [box.x + at(x, box.w - a * view.w), box.y + at(y, box.h - d * view.h)];
  return { a, b: 0, c: 0, d, e: e - a * view.x, f: f - d * view.y };
}

/** A `transform` attribute as one map. */
export function transformOf(typed: string | undefined): Affine {
  let m = IDENTITY;
  for (const s of (typed ?? "").matchAll(STEP)) {
    const n = (s[2] ?? "").split(/[\s,]+/u).filter((x) => x !== "").map((x) => Number.parseFloat(x));
    if (n.every((x) => Number.isFinite(x))) m = compose(m, stepOf(s[1] ?? "", n));
  }
  return m;
}

const across = (m: Affine): number => Math.hypot(m.a, m.b);
const down = (m: Affine): number => Math.hypot(m.c, m.d);

/** How much larger a map draws a length that has no direction, a line's width. */
export const scaleOf = (m: Affine): number => Math.sqrt(Math.abs(m.a * m.d - m.b * m.c));
/** How much taller it draws words. */
export const tallOf = (m: Affine): number => down(m);

export const isSkewed = (m: Affine): boolean =>
  Math.abs(m.a * m.c + m.b * m.d) > 0.001 * across(m) * down(m) + 1e-9;

const tidy = (deg: number): number => {
  const d = Math.round(((deg % 360) + 360) * 1000) / 1000;
  return d >= 360 ? d - 360 : d;
};

/** A box under the map, with the turn the map gives it. */
export function placed(m: Affine, r: Area): Place {
  const [cx, cy] = apply(m, [r.x + r.w / 2, r.y + r.h / 2]);
  const [w, h] = [r.w * across(m), r.h * down(m)];
  return { x: cx - w / 2, y: cy - h / 2, w, h, turn: tidy((Math.atan2(m.b, m.a) * 180) / Math.PI) };
}

/** The place of a shape that looks the same upside down and in a mirror: a quarter turn is its sides changed over. */
export function settled(p: Place): Place {
  const quarter = Math.abs((p.turn % 180) - 90) < 0.01;
  if (quarter) return { x: p.x + (p.w - p.h) / 2, y: p.y + (p.h - p.w) / 2, w: p.h, h: p.w, turn: 0 };
  const turn = p.turn % 180;
  return { ...p, turn: turn < 0.01 || turn > 179.99 ? 0 : turn };
}
