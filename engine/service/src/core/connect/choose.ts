// The sides a new connector joins its two pieces by, as a person would draw it: of the middles of their sides, the pair
// whose way between them is short, turns little and runs through no other piece, its words or another connector; where
// two arrows out of a decision leave it at different points and none leaves a piece where another comes in; and, of two
// ways as good, the one the slide's other connectors between pieces that stand so take.
import { drawnPath } from "./path.ts";
import { routed, type End, type Kind, type Route } from "./route.ts";
import { sideOf, siteAtSide, type Side } from "./sides.ts";
import { sitesOf, wayOf, type Site, type Stood } from "./sites.ts";
import { crosses } from "./through.ts";
import { seenBox, type Point, type Rect } from "./space.ts";
import type { Joined, Tie } from "./ties.ts";

/** An end to join: its piece, and the side where one is asked for. */
export interface Wish {
  readonly on: Stood;
  readonly side: Side | null;
}

export interface Chosen {
  readonly start: Site;
  readonly end: Site;
  readonly kind: Kind;
}

const MAIN: readonly Side[] = ["top", "right", "bottom", "left"];
const INCH = 914_400;
/** What a way costs beside its length in inches. */
const COST = { turn: 0.6, piece: 20, words: 5, along: 3, over: 1, against: 1.5, shared: 0.3, decision: 8, slant: 2, likeOthers: -1.5 };

const sitesFor = ({ on, side }: Wish): Site[] => {
  const asked = side === null ? null : siteAtSide(on, side);
  if (asked !== null) return [asked];
  const main = MAIN.flatMap((s) => siteAtSide(on, s) ?? []);
  return main.length > 0 ? main : sitesOf(on);
};

const endAt = (on: Stood, s: Site): End => ({ at: s.at, way: wayOf(s.at, s.out), box: seenBox(on.xfrm, on.groups) });

/** The points on the slide a connector of `kind` between two sites goes through. */
export function pathOf(kind: Kind, from: readonly [Stood, Site], to: readonly [Stood, Site]): Point[] {
  const r: Route = routed(kind, endAt(...from), endAt(...to));
  const adjusts = Object.fromEntries(r.adjusts.map((v, i) => [`adj${i + 1}`, v]));
  return drawnPath({ geometry: r.preset, adjusts }, { ...r, child: null }, []);
}

const runsOf = (path: readonly Point[]): (readonly [Point, Point])[] =>
  path.slice(1).flatMap((b, i) => {
    const a = path[i] ?? b;
    return Math.hypot(b[0] - a[0], b[1] - a[1]) < 1 ? [] : [[a, b] as const];
  });
const isAcross = ([a, b]: readonly [Point, Point]): boolean => Math.abs(b[1] - a[1]) < 1;
const isUpright = ([a, b]: readonly [Point, Point]): boolean => Math.abs(b[0] - a[0]) < 1;

/** Whether two paths run along one another for more than a tenth of an inch. */
export function runsAlong(p: readonly Point[], q: readonly Point[]): boolean {
  const near = 0.04 * INCH;
  const over = (a: number, b: number, c: number, d: number): number =>
    Math.min(Math.max(a, b), Math.max(c, d)) - Math.max(Math.min(a, b), Math.min(c, d));
  return runsOf(p).some((r) =>
    runsOf(q).some((s) => {
      const [[a, b], [c, d]] = [r, s];
      if (isAcross(r) && isAcross(s)) return Math.abs(a[1] - c[1]) < near && over(a[0], b[0], c[0], d[0]) > 0.1 * INCH;
      return isUpright(r) && isUpright(s) && Math.abs(a[0] - c[0]) < near && over(a[1], b[1], c[1], d[1]) > 0.1 * INCH;
    }),
  );
}

/** Whether two paths cross, their ends and turns apart. */
function runsOver(p: readonly Point[], q: readonly Point[]): boolean {
  const side = ([a, b]: readonly [Point, Point], c: Point): number =>
    Math.sign((b[0] - a[0]) * (c[1] - a[1]) - (b[1] - a[1]) * (c[0] - a[0]));
  return runsOf(p).some((r) =>
    runsOf(q).some((s) => side(r, s[0]) * side(r, s[1]) < 0 && side(s, r[0]) * side(s, r[1]) < 0),
  );
}

const midOf = (s: Stood): Point => {
  const { l, t, r, b } = seenBox(s.xfrm, s.groups);
  return [(l + r) / 2, (t + b) / 2];
};
/** How one piece stands from another: left or right of it, above or below. */
function standsFrom(a: Stood, b: Stood): readonly [number, number] {
  const [[x1, y1], [x2, y2]] = [midOf(a), midOf(b)];
  const sign = (v: number): number => (Math.abs(v) < 0.1 * INCH ? 0 : Math.sign(v));
  return [sign(x2 - x1), sign(y2 - y1)];
}

/** A shape that asks a question: each arrow out of it leaves at a point of its own. */
const decides = (s: Stood): boolean => /^(?:diamond|flowChartDecision)$/u.test(s.piece.geometry ?? "");

/** What an end costs at a site for the connectors that are glued there. */
function shareCost(at: Tie, leaves: boolean, others: readonly Joined[]): number {
  const here = others.flatMap((o) => [
    ...(o.start !== null && o.start.on === at.on && o.start.glue.idx === at.glue.idx ? [true] : []),
    ...(o.end !== null && o.end.on === at.on && o.end.glue.idx === at.glue.idx ? [false] : []),
  ]);
  if (here.length === 0) return 0;
  if (leaves && decides(at.on)) return COST.decision;
  return here.some((out) => out !== leaves) ? COST.against : COST.shared;
}

/** How a straight line leaves a site aslant: 0 along its way, 1 across it, 2 back into the piece. */
function slant(s: Site, to: Point): number {
  const [ox, oy] = [s.out[0] - s.at[0], s.out[1] - s.at[1]];
  const [dx, dy] = [to[0] - s.at[0], to[1] - s.at[1]];
  const long = Math.hypot(ox, oy) * Math.hypot(dx, dy);
  return long === 0 ? 0 : 1 - (ox * dx + oy * dy) / long;
}

export interface Around {
  /** The pieces a connector should not run through, and the small ones that hold words beside another connector. */
  readonly pieces: readonly Rect[];
  readonly words: readonly Rect[];
  readonly others: readonly Joined[];
}

const lengthOf = (path: readonly Point[]): number =>
  runsOf(path).reduce((n, [a, b]) => n + Math.hypot(b[0] - a[0], b[1] - a[1]), 0);

/** The kind the slide's connectors turn by, where two sides do not face each other in one line. */
function usualKind(others: readonly Joined[]): Kind {
  const kinds = others.map((o) => ({ g: o.c.piece.geometry ?? "", path: o.path }));
  const [bent, curved] = [/^bent/u, /^curved/u].map((re) => kinds.filter((k) => re.test(k.g)).length) as [number, number];
  if (bent + curved > 0) return curved > bent ? "curved" : "elbow";
  const aslant = kinds.some((k) => runsOf(k.path).some((r) => !isAcross(r) && !isUpright(r)));
  return aslant ? "straight" : "elbow";
}

/** How the connector between two chosen sites goes, where its line does not say. */
function kindFor(kind: Kind | null, path: readonly Point[], others: readonly Joined[]): Kind {
  if (kind !== null) return kind;
  const inLine = runsOf(path).every(isAcross) || runsOf(path).every(isUpright);
  const anyStraight = others.length === 0 || others.some((o) => !/^(?:bent|curved)/u.test(o.c.piece.geometry ?? ""));
  return inLine && anyStraight ? "straight" : usualKind(others);
}

/** The sites and the way of a new connector from one piece to another; null where a piece has no site. */
export function chosen(from: Wish, to: Wish, kind: Kind | null, a: Around): Chosen | null {
  const drawnAs = kind ?? usualKind(a.others);
  const stands = standsFrom(from.on, to.on);
  const like = new Set(
    a.others.flatMap(({ start, end }) => {
      if (start === null || end === null || `${standsFrom(start.on, end.on)}` !== `${stands}`) return [];
      return [`${sideOf(start.on, start.glue.idx)} ${sideOf(end.on, end.glue.idx)}`];
    }),
  );
  let best: { cost: number; start: Site; end: Site; path: Point[] } | null = null;
  for (const start of sitesFor(from))
    for (const end of sitesFor(to)) {
      const path = pathOf(drawnAs, [from.on, start], [to.on, end]);
      const tie = (on: Stood, s: Site): Tie => ({ on, glue: { idx: s.idx, share: [0, 0] } });
      const cost =
        lengthOf(path) / INCH +
        COST.turn * (runsOf(path).length - 1) +
        COST.piece * a.pieces.filter((b) => crosses(path, b)).length +
        COST.words * a.words.filter((b) => crosses(path, b)).length +
        COST.along * a.others.filter((o) => runsAlong(path, o.path)).length +
        COST.over * a.others.filter((o) => runsOver(path, o.path)).length +
        shareCost(tie(from.on, start), true, a.others) +
        shareCost(tie(to.on, end), false, a.others) +
        (drawnAs === "straight" ? COST.slant * (slant(start, end.at) + slant(end, start.at)) : 0) +
        (like.has(`${sideOf(from.on, start.idx)} ${sideOf(to.on, end.idx)}`) ? COST.likeOthers : 0);
      if (best === null || cost < best.cost - 1e-6) best = { cost, start, end, path };
    }
  return best === null ? null : { start: best.start, end: best.end, kind: kindFor(kind, best.path, a.others) };
}
