// A path's lines and curves in the drawing's own units, as a freeform or, where it is one straight stroke, a line.
import { parsePathData, type Segment } from "../icons/index.ts";
import { apply, type Affine } from "../fit/geometry.ts";
import { boundsOf, type DrawnPart, type Geometry, type Area } from "./model.ts";
import type { SvgNode } from "./svg-markup.ts";
import { fillInk, strokeOf, type Style, type StyleKit } from "./svg-style.ts";
import { scaleOf } from "./svg-transform.ts";

type Point = readonly [number, number];

/** A quarter circle's handle over its radius. */
const KAPPA = 0.5523;

function under(m: Affine, s: Segment): Segment {
  if (s[0] === "Z") return s;
  if (s[0] !== "C") return [s[0], ...apply(m, [s[1], s[2]])];
  const [a, b, c] = [apply(m, [s[1], s[2]]), apply(m, [s[3], s[4]]), apply(m, [s[5], s[6]])];
  return ["C", ...a, ...b, ...c];
}

const cubicAt = (p: readonly [number, number, number, number], t: number): number => {
  const u = 1 - t;
  return u * u * u * p[0] + 3 * u * u * t * p[1] + 3 * u * t * t * p[2] + t * t * t * p[3];
};

/** Where along a curve one of its coordinates turns back. */
function turnsOf([p0, p1, p2, p3]: readonly [number, number, number, number]): number[] {
  const [a, b, c] = [p3 - 3 * p2 + 3 * p1 - p0, 2 * (p2 - 2 * p1 + p0), p1 - p0];
  const at = Math.abs(a) < 1e-9 ? [-c / b] : [1, -1].map((s) => (-b + s * Math.sqrt(b * b - 4 * a * c)) / (2 * a));
  return at.filter((t) => t > 0 && t < 1);
}

/** The points that bound what a path draws: its ends, and where its curves turn. */
function reachOf(segments: readonly Segment[]): Point[] {
  const out: Point[] = [];
  let at: Point = [0, 0];
  for (const s of segments) {
    if (s[0] === "Z") continue;
    const to: Point = s[0] === "C" ? [s[5], s[6]] : [s[1], s[2]];
    if (s[0] === "C") {
      const [x, y] = [[at[0], s[1], s[3], s[5]] as const, [at[1], s[2], s[4], s[6]] as const];
      for (const t of [...turnsOf(x), ...turnsOf(y)]) out.push([cubicAt(x, t), cubicAt(y, t)]);
    }
    out.push(to);
    at = to;
  }
  return out;
}

/** A rectangle's outline with its corners rounded. */
function roundOf({ x, y, w, h }: Area, r: number): Segment[] {
  const [e, f, i] = [x + w, y + h, r * (1 - KAPPA)];
  return [
    ["M", x + r, y],
    ["L", e - r, y],
    ["C", e - i, y, e, y + i, e, y + r],
    ["L", e, f - r],
    ["C", e, f - i, e - i, f, e - r, f],
    ["L", x + r, f],
    ["C", x + i, f, x, f - i, x, f - r],
    ["L", x, y + r],
    ["C", x, y + i, x + i, y, x + r, y],
    ["Z"],
  ];
}

/** The outline of a box's shape, for one no box and turn give, or whose line is drawn in part. */
export function outlineOf(r: Area, g: Geometry): Segment[] {
  const [x, y, w, h] = [r.x, r.y, r.w, r.h];
  if (g.kind === "round") return roundOf(r, g.radius);
  if (g.kind !== "preset" || g.prst === "rect")
    return [["M", x, y], ["L", x + w, y], ["L", x + w, y + h], ["L", x, y + h], ["Z"]];
  const [cx, cy, a, b] = [x + w / 2, y + h / 2, w / 2, h / 2];
  const [i, j] = [a * KAPPA, b * KAPPA];
  return [
    ["M", cx + a, cy],
    ["C", cx + a, cy + j, cx + i, cy + b, cx, cy + b],
    ["C", cx - i, cy + b, cx - a, cy + j, cx - a, cy],
    ["C", cx - a, cy - j, cx - i, cy - b, cx, cy - b],
    ["C", cx + i, cy - b, cx + a, cy - j, cx + a, cy],
    ["Z"],
  ];
}

/** An element's `d` as segments; none where it is no path, which is named. */
export function dataOf(k: StyleKit, n: SvgNode): readonly Segment[] {
  const d = n.attributes.get("d") ?? "";
  try {
    return parsePathData(d);
  } catch (e) {
    k.say(n.line, `its path is not drawn: ${(e as Error).message.replace(/^path data "[\s\S]*": /u, "")}`);
    return [];
  }
}

/** A `points` list as segments, closed for a polygon. */
export function pointsOf(n: SvgNode, closed: boolean): Segment[] {
  const v = (n.attributes.get("points") ?? "").trim().split(/[\s,]+/u).map(Number);
  const out: Segment[] = [];
  for (let i = 0; i + 1 < v.length; i += 2) {
    const [x = Number.NaN, y = Number.NaN] = [v[i], v[i + 1]];
    if (!Number.isFinite(x) || !Number.isFinite(y)) break;
    out.push([i === 0 ? "M" : "L", x, y]);
  }
  return closed && out.length > 2 ? [...out, ["Z"]] : out;
}

export interface PathHere {
  readonly style: Style;
  readonly m: Affine;
}

/** What a path draws under its map: a line, a freeform, or nothing. */
export function pathParts(k: StyleKit, n: SvgNode, h: PathHere, typed: readonly Segment[], name: string | null): DrawnPart[] {
  const segments = typed.map((s) => under(h.m, s));
  const box = boundsOf(reachOf(segments));
  if (box === null) return [];
  const stroke = strokeOf(h.style, scaleOf(h.m));
  const said = { kind: "shape", name, line: n.line, words: [] } as const;
  const [from, to] = segments;
  if (segments.length === 2 && from?.[0] === "M" && to?.[0] === "L") {
    if (stroke === null) {
      k.say(n.line, 'it has no `stroke`, so nothing of it is drawn: write `stroke="tx1"`');
      return [];
    }
    // A line runs from left to right, or straight down, its arrowheads where they were.
    const back = to[1] < from[1] || (to[1] === from[1] && to[2] < from[2]);
    const [a, b] = back ? [to, from] : [from, to];
    const heads = back ? { start: stroke.heads.end, end: stroke.heads.start } : stroke.heads;
    return [{ ...said, at: { ...box, turn: 0 }, geometry: { kind: "line", rising: b[2] < a[2] }, fill: null, stroke: { ...stroke, heads } }];
  }
  // An open stroke with no fill said is a line, as whoever typed it means, not the blot SVG makes of it.
  const open = segments.at(-1)?.[0] !== "Z";
  const fill = open && stroke !== null && h.style.fill === undefined ? null : fillInk(h.style);
  if (fill === null && stroke === null) return [];
  return [{ ...said, at: { ...box, turn: 0 }, geometry: { kind: "path", segments }, fill, stroke }];
}
