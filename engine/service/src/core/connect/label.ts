// The words beside a connector, "Yes" by an arrow out of a decision: a small text box of one line, close to the run it
// names. It goes with the connector when its ends move: as far along from the nearer end as it was, on the same side
// of the run and as far off it, and above a run that now goes across or right of one that now goes down.
import type { PieceModel } from "../pml/index.ts";
import type { Point, Rect } from "./space.ts";

const INCH = 914_400;
/** The most a label's box stands off the run it names, and the largest box one has, in EMU. */
const BESIDE = 0.15 * INCH;
const [WIDE, HIGH] = [2.5 * INCH, 0.6 * INCH];
const WORDS = 30;

/** Whether a piece can be a connector's label: a free text box of one short line. */
export function labels(p: PieceModel): boolean {
  if (p.kind !== "text" || p.placeholder !== null || p.hidden || p.rotation !== 0) return false;
  const words = p.text?.paragraphs.map((x) => x.runs.map((r) => (r.kind === "text" ? r.text : "")).join("").trim());
  const [one] = words ?? [];
  return words?.length === 1 && one !== undefined && one !== "" && one.length <= WORDS && p.box.w <= WIDE && p.box.h <= HIGH;
}

const middleOf = (b: Rect): Point => [(b.l + b.r) / 2, (b.t + b.b) / 2];
const lengthOf = ([x1, y1]: Point, [x2, y2]: Point): number => Math.hypot(x2 - x1, y2 - y1);

/** A place on a path: how far along it from its start, the point there, and whether its run goes across. */
interface Spot {
  readonly along: number;
  readonly at: Point;
  readonly across: boolean;
}

const runsOf = (path: readonly Point[]): (readonly [Point, Point])[] =>
  path.slice(1).map((to, i) => [path[i] ?? to, to] as const);
const isAcross = ([x1, y1]: Point, [x2, y2]: Point): boolean => Math.abs(x2 - x1) >= Math.abs(y2 - y1);
export const totalOf = (path: readonly Point[]): number => runsOf(path).reduce((n, [a, b]) => n + lengthOf(a, b), 0);

/** The place on a path nearest a point. */
function nearest(path: readonly Point[], [x, y]: Point): Spot | null {
  let [best, off, from]: [Spot | null, number, number] = [null, Infinity, 0];
  for (const [a, b] of runsOf(path)) {
    const long = lengthOf(a, b);
    const [dx, dy] = [b[0] - a[0], b[1] - a[1]];
    const share = long === 0 ? 0 : Math.min(1, Math.max(0, ((x - a[0]) * dx + (y - a[1]) * dy) / long ** 2));
    const at: Point = [a[0] + dx * share, a[1] + dy * share];
    const d = lengthOf(at, [x, y]);
    if (d < off) [best, off] = [{ along: from + long * share, at, across: isAcross(a, b) }, d];
    from += long;
  }
  return best;
}

function spotAt(path: readonly Point[], along: number): Spot | null {
  let left = Math.max(0, along);
  let last: Spot | null = null;
  for (const [a, b] of runsOf(path)) {
    const long = lengthOf(a, b);
    if (long === 0) continue;
    const share = Math.min(1, left / long);
    last = { along, at: [a[0] + (b[0] - a[0]) * share, a[1] + (b[1] - a[1]) * share], across: isAcross(a, b) };
    if (left <= long) return last;
    left -= long;
  }
  return last;
}

/** How far a box stands off a path; 0 where the path runs through it. */
export function offPath(b: Rect, path: readonly Point[]): number {
  const s = nearest(path, middleOf(b));
  if (s === null) return Infinity;
  const [dx, dy] = [Math.max(b.l - s.at[0], 0, s.at[0] - b.r), Math.max(b.t - s.at[1], 0, s.at[1] - b.b)];
  return Math.hypot(dx, dy);
}

export const isBeside = (b: Rect, path: readonly Point[]): boolean => offPath(b, path) <= BESIDE;

/** The step a label at `b` beside the path `was` takes to stand as it did beside `now`. */
export function labelStep(b: Rect, was: readonly Point[], now: readonly Point[]): Point {
  const mid = middleOf(b);
  const spot = nearest(was, mid);
  const [had, has] = [totalOf(was), totalOf(now)];
  if (spot === null) return [0, 0];
  const fromEnd = had - spot.along;
  const along = spot.along <= fromEnd ? Math.min(spot.along, has / 2) : Math.max(has - fromEnd, has / 2);
  const to = spotAt(now, along);
  if (to === null) return [0, 0];
  const off: Point = [mid[0] - spot.at[0], mid[1] - spot.at[1]];
  if (to.across === spot.across) return [to.at[0] + off[0] - mid[0], to.at[1] + off[1] - mid[1]];
  const clear = Math.max(0, spot.across ? Math.abs(off[1]) - (b.b - b.t) / 2 : Math.abs(off[0]) - (b.r - b.l) / 2);
  const turned: Point = to.across ? [0, -(clear + (b.b - b.t) / 2)] : [clear + (b.r - b.l) / 2, 0];
  return [to.at[0] + turned[0] - mid[0], to.at[1] + turned[1] - mid[1]];
}
