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

const wordless = (p: PieceModel): boolean => p.text?.paragraphs.every((x) => x.runs.length === 0) ?? true;

/** Whether a piece shows, so that a line through it is seen to run through it. */
const shows = (p: PieceModel): boolean =>
  !p.hidden &&
  p.kind !== "connector" &&
  p.kind !== "group" &&
  !(p.placeholder !== null && wordless(p)) &&
  !((p.kind === "shape" || p.kind === "text") && p.fill === "none" && wordless(p));

/** A slide's pieces that show, each with its box, and those of them that lie behind others, as a lane does. */
export interface Shown {
  readonly boxes: ReadonlyMap<Stood, Rect>;
  readonly behind: ReadonlySet<Stood>;
}

export function shownOn(all: readonly Stood[]): Shown {
  const boxes = new Map(all.filter((s) => shows(s.piece)).map((s) => [s, seenBox(s.xfrm, s.groups)] as const));
  const behind = [...boxes].filter(([s, b]) =>
    [...boxes].some(([o, c]) => o !== s && !s.groups.includes(o.xfrm) && !same(b, c) && holds(b, c)),
  );
  return { boxes, behind: new Set(behind.map(([s]) => s)) };
}

/** The pieces a connector between two of them should not run through, less the lanes and panels that hold either. */
export function inTheWay({ boxes, behind }: Shown, ends: readonly Stood[]): Stood[] {
  const own = ends.map((e) => seenBox(e.xfrm, e.groups));
  return [...boxes].flatMap(([s, b]) =>
    ends.includes(s) || (!behind.has(s) && !own.some((o) => holds(b, o))) ? [s] : [],
  );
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
