// Whether a connector runs through a piece, and the pieces of a slide one is not to run through: every shape, picture,
// table and text box but those that lie behind, as a lane or a panel does that holds what the connector joins.
import type { PieceModel } from "../pml/index.ts";
import { isBeside, labels, offPath } from "./label.ts";
import type { Stood } from "./sites.ts";
import { seenBox, type Point, type Rect } from "./space.ts";
import type { Joined } from "./ties.ts";

/** How far inside a piece's edge a run has to be to be in it, in EMU: a line along an edge or to a site is not. */
const IN = 22_860;

/** Whether a segment enters a box, by the parts of it cut off at each side (Liang and Barsky). */
function enters([x1, y1]: Point, [x2, y2]: Point, { l, t, r, b }: Rect): boolean {
  let [from, to] = [0, 1];
  for (const [d, near, far] of [
    [x2 - x1, l - x1, r - x1],
    [y2 - y1, t - y1, b - y1],
  ] as const) {
    if (d === 0) {
      if (near > 0 || far < 0) return false;
      continue;
    }
    const [p, q] = [near / d, far / d].sort((u, v) => u - v) as [number, number];
    [from, to] = [Math.max(from, p), Math.min(to, q)];
    if (from > to) return false;
  }
  return true;
}

/** Whether a path runs through a box. */
export function crosses(path: readonly Point[], { l, t, r, b }: Rect): boolean {
  const inner = { l: l + IN, t: t + IN, r: r - IN, b: b - IN };
  if (inner.l >= inner.r || inner.t >= inner.b) return false;
  return path.slice(1).some((p, i) => enters(path[i] ?? p, p, inner));
}

const holds = (a: Rect, b: Rect): boolean => a.l <= b.l + IN && a.t <= b.t + IN && a.r >= b.r - IN && a.b >= b.b - IN;

/** Whether a piece shows, so that a line through it is seen to run through it. */
const shows = (p: PieceModel): boolean =>
  !p.hidden &&
  p.kind !== "connector" &&
  p.kind !== "group" &&
  !(p.placeholder !== null && (p.text?.paragraphs.every((x) => x.runs.length === 0) ?? true)) &&
  !(p.kind === "shape" && p.fill === "none" && p.text === null);

/** The pieces a connector between two of them should not run through, less the lanes and panels that hold either. */
export function inTheWay(all: readonly Stood[], ends: readonly Stood[]): Stood[] {
  const own = ends.map((e) => seenBox(e.xfrm, e.groups));
  return all.filter((s) => {
    if (!shows(s.piece)) return false;
    const b = seenBox(s.xfrm, s.groups);
    if (ends.includes(s)) return true;
    // A piece that holds an end, or one that holds other pieces of the slide, lies behind them.
    if (own.some((o) => holds(b, o))) return false;
    return !all.some((o) => o !== s && !s.groups.includes(o.xfrm) && shows(o.piece) && !same(b, seenBox(o.xfrm, o.groups)) && holds(b, seenBox(o.xfrm, o.groups)));
  });
}

const same = (a: Rect, b: Rect): boolean => holds(a, b) && holds(b, a);

/** The words that stand beside a connector, each with it: the nearest, and nothing glued to one. */
export function wordsBeside(all: readonly Stood[], lines: readonly Joined[]): Map<Stood, Joined> {
  const out = new Map<Stood, Joined>();
  const glued = new Set(lines.flatMap((j) => [j.start?.on, j.end?.on]));
  for (const s of all) {
    if (!labels(s.piece) || glued.has(s)) continue;
    const b = seenBox(s.xfrm, s.groups);
    const [near] = lines
      .filter((j) => isBeside(b, j.path))
      .sort((x, y) => offPath(b, x.path) - offPath(b, y.path));
    if (near !== undefined) out.set(s, near);
  }
  return out;
}
