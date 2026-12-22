// Where new words stand beside a connector: by the run that leaves its first piece, above one that goes across and right
// of one that goes down, else further along it or by a later run; on no piece, no other words and no connector, a later
// run of their own among them, across no lane's edge, and nearer their own connector than another. Where two pieces
// stand too close for that they go past both; where that is no free place either, on the connector's middle, to be
// drawn on a ground of their own.
import { isBeside, labels, offPath } from "./label.ts";
import type { Stood } from "./sites.ts";
import { seenBox, type Point, type Rect } from "./space.ts";
import { crosses, holds } from "./through.ts";
import type { Joined } from "./ties.ts";

const INCH = 914_400;
/** How far words stand from the pieces at a run's ends, and the step they are tried at along it. */
const [GAP, STEP] = [0.05 * INCH, 0.1 * INCH];
/** How much of a text box's edge may lie on another piece: less than its insets, which hold no words. */
const BARE = 0.05 * INCH;
/** What a run shows of itself at each end of words that stand on it, and how far off one words past its pieces stand. */
const [SHOWN, PAST] = [0.15 * INCH, 0.75 * INCH];
/** How far words stand off a run beside them, whose line a ground of theirs then leaves whole. */
const OFF = 0.02 * INCH;
/** What another connector under words costs beside the area of the pieces they cover: a twentieth of a square inch. */
const LINE = 0.05 * INCH ** 2;

/** What is on a slide where words are to stand beside a connector. */
export interface Ground {
  /** The connector's points, and the boxes of the two pieces it joins. */
  readonly path: readonly Point[];
  readonly ends: readonly Rect[];
  readonly slide: Rect;
  readonly pieces: readonly Rect[];
  /** The pieces that lie behind others, as a lane does. */
  readonly lanes: readonly Rect[];
  /** The slide's other connectors. */
  readonly lines: readonly (readonly Point[])[];
  /** Whether the words have a ground of their own already, as those on another connector do. */
  readonly grounded: boolean;
}

export interface Spot {
  readonly at: Rect;
  /** Whether it covers something, so that the words need a ground of their own to be read. */
  readonly covers: boolean;
}

type Run = readonly [Point, Point];
interface Size {
  readonly w: number;
  readonly h: number;
}

const over = (a: Rect, b: Rect): boolean => a.l < b.r && b.l < a.r && a.t < b.b && b.t < a.b;
const less = ({ l, t, r, b }: Rect, by: number): Rect => ({ l: l + by, t: t + by, r: r - by, b: b - by });
const rectAt = (l: number, t: number, { w, h }: Size): Rect => ({ l, t, r: l + w, b: t + h });
const isAcross = ([[x1, y1], [x2, y2]]: Run): boolean => Math.abs(x2 - x1) >= Math.abs(y2 - y1);
const longOf = ([[x1, y1], [x2, y2]]: Run): number => Math.max(Math.abs(x2 - x1), Math.abs(y2 - y1));
const onLine = ([a, b]: Run, c: Point): boolean =>
  Math.abs((b[0] - a[0]) * (c[1] - b[1]) - (b[1] - a[1]) * (c[0] - b[0])) < longOf([a, b]) && (b[0] - a[0]) * (c[0] - b[0]) + (b[1] - a[1]) * (c[1] - b[1]) > 0;
/** A path's runs, those that go on in line as one: an elbow between two sides in line is drawn straight. */
const runsOf = (path: readonly Point[]): Run[] =>
  path.slice(1).reduce<Run[]>((runs, to, i) => {
    const from = path[i] ?? to;
    const last = runs.at(-1);
    if (longOf([from, to]) === 0) return runs;
    return last !== undefined && onLine(last, to) ? [...runs.slice(0, -1), [last[0], to]] : [...runs, [from, to]];
  }, []);

/** A connector's runs; one of no length, between two pieces that touch, goes a hair the way from the one to the other. */
function runsBetween(path: readonly Point[], ends: readonly Rect[]): Run[] {
  const runs = runsOf(path);
  const [[x, y] = [0, 0], a, b] = [path[0], ends[0], ends[1]];
  if (runs.length > 0 || a === undefined || b === undefined) return runs;
  const [dx, dy] = [(b.l + b.r - a.l - a.r) / 2, (b.t + b.b - a.t - a.b) / 2];
  return [Math.abs(dx) >= Math.abs(dy) ? [[x - Math.sign(dx), y], [x + Math.sign(dx), y]] : [[x, y - Math.sign(dy)], [x, y + Math.sign(dy)]]];
}

/** The two places by a run with their middle `along` it, clear of a run that slants: above and under, or right and left. */
function sidesAt(run: Run, along: number, size: Size): Rect[] {
  const [from, to] = run;
  const [k, o] = isAcross(run) ? ([0, 1] as const) : ([1, 0] as const);
  const step = Math.sign(to[k] - from[k]);
  const half = (k === 0 ? size.w : size.h) / 2;
  const offAt = (d: number): number => from[o] + ((to[o] - from[o]) * Math.min(longOf(run), Math.max(0, d))) / longOf(run);
  const off = [offAt(along - half), offAt(along + half)];
  const mid = from[k] + step * along;
  return k === 0
    ? [rectAt(mid - half, Math.min(...off) - OFF - size.h, size), rectAt(mid - half, Math.max(...off) + OFF, size)]
    : [rectAt(Math.max(...off) + OFF, mid - half, size), rectAt(Math.min(...off) - OFF - size.w, mid - half, size)];
}

/** The places along a run, from the end it starts at. */
function placesBy(run: Run, size: Size): Rect[] {
  const long = longOf(run);
  const first = Math.min(long / 2, (isAcross(run) ? size.w : size.h) / 2 + GAP);
  const steps = Math.floor((long - 2 * first) / STEP);
  return Array.from({ length: steps + 1 }, (_, i) => sidesAt(run, first + i * STEP, size)).flat();
}

/** The box round the pieces a connector joins. */
const roundOf = (ends: readonly Rect[]): Rect => ({
  l: Math.min(...ends.map((e) => e.l)),
  t: Math.min(...ends.map((e) => e.t)),
  r: Math.max(...ends.map((e) => e.r)),
  b: Math.max(...ends.map((e) => e.b)),
});

/** The two places past the pieces a connector joins, by the middle of its longest run. */
function pastEnds({ path, ends }: Ground, run: Run, size: Size): Rect[] {
  const [a, b] = sidesAt(run, longOf(run) / 2, size);
  if (a === undefined || b === undefined || ends.length === 0) return [];
  const all = roundOf(ends);
  const past = isAcross(run)
    ? [rectAt(a.l, all.t - size.h, size), rectAt(b.l, all.b, size)]
    : [rectAt(all.r, a.t, size), rectAt(all.l - size.w, b.t, size)];
  return past.filter((s) => offPath(s, path) <= PAST).sort((p, q) => offPath(p, path) - offPath(q, path));
}

/** Whether words stand past the two pieces of a connector whose longest run is too short for them, as `pastEnds` puts them. */
function isPast(b: Rect, { path, start, end }: Joined): boolean {
  if (start === null || end === null || offPath(b, path) > PAST) return false;
  const ends = [start.on, end.on].map((s) => seenBox(s.xfrm, s.groups));
  const [run] = runsBetween(path, ends).sort((x, y) => longOf(y) - longOf(x));
  if (run === undefined) return false;
  const all = roundOf(ends);
  const [k, size] = isAcross(run) ? ([0, b.r - b.l] as const) : ([1, b.b - b.t] as const);
  const mid = (k === 0 ? b.l + b.r : b.t + b.b) / 2;
  const [from, to] = [Math.min(run[0][k], run[1][k]), Math.max(run[0][k], run[1][k])];
  const gaps = k === 0 ? [all.t - b.b, b.t - all.b] : [b.l - all.r, all.l - b.r];
  return longOf(run) < size && mid >= from && mid <= to && gaps.some((g) => Math.abs(g) <= GAP);
}

/**
 * The words that stand beside a connector, each with it: the nearest, else the one whose two pieces they stand past;
 * nothing glued to one.
 */
export function wordsBeside(all: readonly Stood[], lines: readonly Joined[]): Map<Stood, Joined> {
  const out = new Map<Stood, Joined>();
  const glued = new Set(lines.flatMap((j) => [j.start?.on, j.end?.on]));
  for (const s of all) {
    if (!labels(s.piece) || glued.has(s)) continue;
    const b = seenBox(s.xfrm, s.groups);
    const by = lines.filter((j) => isBeside(b, j.path));
    const [near] = (by.length > 0 ? by : lines.filter((j) => isPast(b, j))).sort((x, y) => offPath(b, x.path) - offPath(b, y.path));
    if (near !== undefined) out.set(s, near);
  }
  return out;
}

const shared = (a: Rect, b: Rect): number =>
  Math.max(0, Math.min(a.r, b.r) - Math.max(a.l, b.l)) * Math.max(0, Math.min(a.b, b.b) - Math.max(a.t, b.t));

/** A box moved onto the slide where it runs past its edge. */
function onto({ l, t, r, b }: Rect, s: Rect): Rect {
  const dx = Math.max(0, s.l - l) - Math.max(0, r - s.r);
  const dy = Math.max(0, s.t - t) - Math.max(0, b - s.b);
  return { l: l + dx, t: t + dy, r: r + dx, b: b + dy };
}

/** The places at the middle of each run: on the run where it shows past both ends of the words, else by it. */
const middles = (runs: readonly Run[], size: Size): Rect[] =>
  runs.flatMap((run) => {
    const [a, b] = sidesAt(run, longOf(run) / 2, size);
    if (a === undefined || b === undefined) return [];
    const room = longOf(run) - (isAcross(run) ? size.w : size.h);
    return room < 2 * SHOWN ? [a, b] : [rectAt((a.l + b.l) / 2, (a.t + b.t) / 2, size)];
  });

/** Of the places by a connector's middle the one that covers least, where none is free. */
function leastOver(g: Ground, runs: readonly Run[], size: Size): Rect | undefined {
  const covered = (s: Rect): number =>
    g.pieces.reduce((n, p) => n + shared(s, p), 0) + g.lines.filter((p) => crosses(p, s)).length * LINE;
  return [...middles(runs, size), ...runs.slice(0, 1).flatMap((r) => pastEnds(g, r, size))]
    .map((s) => onto(s, g.slide))
    .sort((a, b) => covered(a) - covered(b))[0];
}

/** Where words of a size stand beside a connector; `first` where they stand as those by another do, on it where those do. */
export function besideAt(g: Ground, size: Size, first?: Rect): Spot | null {
  const runs = runsBetween(g.path, g.ends);
  const longest = [...runs].sort((a, b) => longOf(b) - longOf(a));
  const free = (s: Rect, by: number): boolean => {
    const words = less(s, by);
    return (
      holds(g.slide, s) &&
      !g.pieces.some((p) => over(words, p)) &&
      ![...(g.grounded && s === first ? [] : [g.path]), ...g.lines].some((p) => crosses(p, words)) &&
      !g.lanes.some((p) => over(words, p) && !holds(p, words))
    );
  };
  const nearest = (s: Rect): boolean => g.lines.every((p) => offPath(s, p) > offPath(s, g.path));
  const by = [...(first === undefined ? [] : [first]), ...runs.flatMap((r) => placesBy(r, size))].filter((s) => isBeside(s, g.path));
  const at =
    by.find((s) => free(s, 0) && nearest(s)) ??
    by.find((s) => free(s, BARE) && nearest(s)) ??
    by.find((s) => free(s, BARE)) ??
    longest.slice(0, 1).flatMap((r) => pastEnds(g, r, size)).find((s) => free(s, BARE));
  if (at !== undefined) return { at, covers: false };
  const middle = leastOver(g, longest, size);
  return middle === undefined ? null : { at: middle, covers: true };
}
