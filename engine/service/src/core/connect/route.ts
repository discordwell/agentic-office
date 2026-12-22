// The way a connector takes between two connection sites, as PowerPoint draws a new one: straight, or an elbow of two
// to five runs (bentConnector2 to 5) or its curve (curvedConnector2 to 5), which leaves each piece the way its site
// faces. Where nothing stands between the pieces the elbow turns half way; where it must go round one, it stands a
// quarter inch off, and a run that passes between two pieces is in the middle of the gap. All of it is worked out in
// the start's own quarter turn, in which the first run goes right, as the presets are drawn (ECMA-376 Part 1,
// presetShapeDefinitions.xml); the connector's turn and flips then put it on the slide.
import type { Emu } from "@agentic-office/types";
import type { Way } from "./sites.ts";
import type { Point, Rect } from "./space.ts";

/** The connector's look: how it goes from end to end. */
export type Kind = "straight" | "elbow" | "curved";

/** One end, in the space the connector is written in; `box`: the piece's it is glued to, none for a loose end. */
export interface End {
  readonly at: Point;
  /** The way out of the piece. */
  readonly way: Way;
  readonly box: Rect | null;
}

/** A connector's own box and turn, its preset, and its adjusts in 100,000ths of its box, adj1 first. */
export interface Route {
  readonly x: Emu;
  readonly y: Emu;
  readonly cx: Emu;
  readonly cy: Emu;
  readonly rot: 0 | 90 | 180 | 270;
  readonly flipH: boolean;
  readonly flipV: boolean;
  readonly preset: string;
  readonly adjusts: readonly number[];
}

/** How far a run stands off a piece it goes round, in EMU: a quarter inch, PowerPoint's. */
export const OFF = 228_600;
/** The least side an adjust can be a share of: one point, as PowerPoint writes a box with no width. */
const LEAST = 12_700;

/** Quarter turns the other way, so that a way out of `q` goes right. */
const unturned = ([x, y]: Point, q: Way): Point =>
  q === 0 ? [x, y] : q === 1 ? [y, -x] : q === 2 ? [-x, -y] : [-y, x];

function boxIn(end: End, from: Point, q: Way): Rect {
  const at = (p: Point): Point => unturned([p[0] - from[0], p[1] - from[1]], q);
  const { l, t, r, b } = end.box ?? { l: end.at[0], t: end.at[1], r: end.at[0], b: end.at[1] };
  const [[x1, y1], [x2, y2]] = [at([l, t]), at([r, b])];
  return { l: Math.min(x1, x2), t: Math.min(y1, y2), r: Math.max(x1, x2), b: Math.max(y1, y2) };
}

/** The elbow's turns: x of its first upright run, y of the run after it, x of the next, as many as it has. */
interface Turns {
  readonly runs: 2 | 3 | 4 | 5;
  /** Where each run stands, from the start; the share of a run half way between the ends is "half". */
  readonly at: readonly (number | "half")[];
}

/** The middle of the gap between two stretches of one axis; null where they meet. */
function gap(a: readonly [number, number], b: readonly [number, number]): number | null {
  if (b[0] > a[1]) return (a[1] + b[0]) / 2;
  return a[0] > b[1] ? (b[1] + a[0]) / 2 : null;
}

/**
 * The turns from a start at 0 that goes right to an end at (dx, dy) that faces `faces`; `a` and `b` the boxes of the
 * pieces at the start and the end.
 */
function turnsOf([dx, dy]: Point, faces: Way, a: Rect, b: Rect): Turns {
  if (faces === 0) return { runs: 3, at: [Math.max(0, dx) + OFF] };
  if (faces === 2) {
    if (dx > 0) return { runs: 3, at: ["half"] };
    const between = gap([a.t, a.b], [b.t, b.b]);
    const [over, under] = [Math.min(a.t, b.t) - OFF, Math.max(a.b, b.b) + OFF];
    const round = Math.abs(over) + Math.abs(dy - over) <= Math.abs(under) + Math.abs(dy - under) ? over : under;
    return { runs: 5, at: [OFF, between ?? round, dx - OFF] };
  }
  // The end faces up (3) or down (1): the last run comes to it from there.
  const down = faces === 3;
  const beyond = down ? dy > 0 : dy < 0;
  if (dx > 0 && beyond) return { runs: 2, at: [] };
  const between = beyond ? gap([a.t, a.b], [b.t, b.b]) : null;
  const y = between ?? (down ? Math.min(a.t, b.t) - OFF : Math.max(a.b, b.b) + OFF);
  const beside = dx > 0 && b.l > a.r ? (a.r + b.l) / 2 : null;
  return { runs: 4, at: [beside ?? Math.max(0, beyond ? 0 : b.r) + OFF, y] };
}

/** The adjust of each turn: a share of the box's width, height, width, in the box's own flipped direction. */
const sharesOf = (t: Turns, [dx, dy]: Point): number[] =>
  t.at.map((v, i) => {
    if (v === "half") return 50_000;
    const side = i % 2 === 0 ? dx : dy;
    const length = Math.max(LEAST, Math.abs(side));
    return Math.round((v / (side < 0 ? -length : length)) * 100_000);
  });

function straight([x1, y1]: Point, [x2, y2]: Point, preset: string): Route {
  const at = { x: Math.min(x1, x2) as Emu, y: Math.min(y1, y2) as Emu };
  const size = { cx: Math.abs(x2 - x1) as Emu, cy: Math.abs(y2 - y1) as Emu };
  return { ...at, ...size, rot: 0, flipH: x2 < x1, flipV: y2 < y1, preset, adjusts: [] };
}

const whole = ([x, y]: Point): Point => [Math.round(x), Math.round(y)];

/** The connector of `kind` from `start` to `end`; `line`: the preset a straight one keeps. */
export function routed(kind: Kind, start: End, end: End, line = "straightConnector1"): Route {
  const [from, to] = [whole(start.at), whole(end.at)];
  if (kind === "straight") return straight(from, to, line);
  const q = start.way;
  const d = unturned([to[0] - from[0], to[1] - from[1]], q);
  const faces = ((end.way - q + 4) % 4) as Way;
  const turns = turnsOf(d, faces, boxIn(start, from, q), boxIn(end, from, q));
  const adjusts = turns.runs === 2 ? [] : sharesOf(turns, d);
  // A side some turn is a share of is never without length.
  const [cx, cy] = [0, 1].map((k) => {
    const shared = turns.at.some((v, i) => v !== "half" && i % 2 === k);
    return Math.max(shared ? LEAST : 0, Math.abs(d[k] ?? 0));
  }) as [number, number];
  const [mx, my] = [(from[0] + to[0]) / 2, (from[1] + to[1]) / 2];
  const flips = { flipH: d[0] < 0, flipV: d[1] < 0 };
  // A first run that goes down, its end to the right, is written as one that goes up and is flipped, as PowerPoint does.
  const up = q === 1 && flips.flipV && !flips.flipH;
  return {
    x: Math.round(mx - cx / 2) as Emu,
    y: Math.round(my - cy / 2) as Emu,
    cx: cx as Emu,
    cy: cy as Emu,
    rot: up ? 270 : ((q * 90) as Route["rot"]),
    ...(up ? { flipH: true, flipV: false } : flips),
    preset: `${kind === "elbow" ? "bent" : "curved"}Connector${turns.runs}`,
    adjusts,
  };
}
