// Arrows drawn from one shape to another and joined to neither, as a script that draws a slide anew leaves them: they
// look right until somebody moves a shape, and then stay behind. Told only where the arrows of the deck are joined to
// their shapes, and of an arrow whose two ends stand at the middles of two shapes' sides, where a joined one ends too.
// So also of a slide whose joined lines gave way to shapes drawn point by point.
import { joinedOn, seenBox, sitesOf, stoodOf, type Joined, type Point, type Site, type Stood } from "../../core/connect/index.ts";
import type { DeckModel, PieceModel, SlideModel } from "../../core/pml/index.ts";
import { slideName } from "./deck-things.ts";
import type { Finding } from "./things.ts";

/** How far from a side's middle an end stands at it, in EMU: 0.03 in. */
const AT = 27_432;
/** Joined arrows from which on a deck is one that joins them, and how many of them there are to a loose one at most. */
const JOINED = 2;
const TO_ONE = 10;

interface Loose {
  readonly line: Joined;
  /** python-pptx joins it as it stands: no turn, no group, and shapes with one site a side, counted from the top to the left. */
  readonly plain: boolean;
}
interface Lines {
  readonly joined: number;
  readonly loose: readonly Loose[];
  /** The lines from shape to shape that are shapes themselves, drawn point by point, which nothing can be joined to. */
  readonly drawn: number;
}

const [TOP, LEFT, BOTTOM, RIGHT] = [3, 2, 1, 0];
const SIDES = [TOP, LEFT, BOTTOM, RIGHT];
const wayOut = ({ at, out }: Site): number => (Math.round(Math.atan2(out[1] - at[1], out[0] - at[0]) / (Math.PI / 2)) + 4) % 4;
/** One site a side, counted from the top to the left, as python-pptx counts them. */
export const foursided = (s: Stood): boolean => {
  const ways = sitesOf(s).map(wayOut);
  return ways.length === SIDES.length && SIDES.every((way, k) => ways[k] === way);
};

const ends = (x: Joined): readonly Point[] => [x.path[0], x.path.at(-1)].filter((p) => p !== undefined);

/** A shape drawn point by point that fills nothing: its outline alone is seen. */
const isLine = (p: PieceModel): boolean => p.geometry === "custom" && p.ownPaths?.paths.length === 0 && p.outline;

function linesOn(s: SlideModel): Lines {
  const all = stoodOf(s.pieces).filter((x) => !x.piece.hidden);
  const lines = joinedOn(all);
  const shapes = all.filter((x) => x.piece.connector === null && x.piece.kind !== "group").map((shape) => ({ shape, sites: sitesOf(shape) }));
  const at = ([x, y]: Point): Stood[] => shapes.flatMap(({ shape, sites }) => (sites.some((c) => Math.hypot(c.at[0] - x, c.at[1] - y) <= AT) ? [shape] : []));
  const loose = lines.flatMap((line): Loose[] => {
    const c = line.c.piece.connector;
    if (c === null || c.start !== null || c.end !== null) return [];
    const [from = [], to = []] = ends(line).map(at);
    const pairs = from.flatMap((a) => to.filter((b) => b !== a).map((b) => [a, b]));
    const plain = line.c.xfrm.rot === 0 && [line.c, ...pairs.flat()].every((x) => x.groups.length === 0) && pairs.flat().every(foursided);
    return pairs.length === 0 ? [] : [{ line, plain }];
  });
  const drawn = shapes.filter(({ shape }) => {
    if (!isLine(shape.piece)) return false;
    const { l, t, r, b } = seenBox(shape.xfrm, shape.groups);
    const across = ([from, to]: readonly [Point, Point]): boolean => at(from).some((x) => x !== shape && at(to).some((y) => y !== shape && y !== x));
    return across([[l, t], [r, b]]) || across([[l, b], [r, t]]);
  }).length;
  return { joined: lines.filter((x) => x.start !== null && x.end !== null).length, loose, drawn };
}

/** Joined lines from which on a slide's drawing is one of them, and drawn ones from which on it was drawn anew. */
const DRAWING = 3;

/** A slide whose joined lines are all gone, with lines in their place that nothing can be joined to. */
function redrawn(now: DeckModel, s: SlideModel, then: SlideModel | undefined): Finding[] {
  if (then === undefined || s.pieces.some((p) => p.connector !== null)) return [];
  const [had, has] = [linesOn(then), linesOn(s)];
  if (had.joined < DRAWING || had.drawn > 0 || has.drawn < DRAWING) return [];
  return [{
    key: `unglued ${slideName(now, s)}`,
    at: slideName(now, s),
    seen: `${has.drawn} lines from one shape to another are shapes of their own, drawn point by point, where ${had.joined} lines were joined to the shapes before: once somebody moves a shape, they stay behind`,
    fix: "Draw each as a connector and join it to the two shapes it stands at (python-pptx: shapes.add_connector, then begin_connect(shape, side) and end_connect(shape, side), side 0 the top, 1 the left, 2 the bottom, 3 the right)",
    rank: 2,
  }];
}

const near = (a: readonly Point[], b: readonly Point[]): boolean => a.every(([x, y], i) => Math.hypot(x - (b[i]?.[0] ?? Infinity), y - (b[i]?.[1] ?? Infinity)) <= AT);

const joinedIn = (ls: readonly Lines[]): number => ls.reduce((n, l) => n + l.joined, 0);
const looseIn = (ls: readonly Lines[]): number => ls.reduce((n, l) => n + l.loose.length, 0);
const joins = (joined: number, loose: number): boolean => joined >= JOINED && loose * TO_ONE <= joined;

/** `was`: the deck as it was, null where none is known; `before`: its slide that each of the new one is. */
export function ungluedFindings(was: DeckModel | null, now: DeckModel, before: (s: SlideModel) => SlideModel | undefined): Finding[] {
  return [...looseLines(was, now, before), ...now.slides.flatMap((s) => redrawn(now, s, before(s)))];
}

function looseLines(was: DeckModel | null, now: DeckModel, before: (s: SlideModel) => SlideModel | undefined): Finding[] {
  const on = new Map(now.slides.map((s) => [s, linesOn(s)] as const));
  if (![...on.values()].some((l) => l.loose.length > 0)) return [];
  const old = (was?.slides ?? []).map(linesOn);
  const drew = joinedIn(old) + looseIn(old) > 0;
  return [...on].flatMap(([s, { loose }]) => {
    const others = [...on].flatMap(([o, l]) => (o === s ? [] : [l]));
    if (!(drew ? joins(joinedIn(old), looseIn(old)) : joins(joinedIn([...on.values()]), looseIn(others)))) return [];
    const then = before(s);
    const stood = then === undefined ? [] : linesOn(then).loose.map((x) => ends(x.line));
    const fresh = loose.filter((x) => !stood.some((o) => near(ends(x.line), o)));
    if (fresh.length === 0) return [];
    const one = fresh.length === 1;
    const what = fresh.some((x) => x.line.c.piece.connector?.heads.start === true || x.line.c.piece.connector?.heads.end === true) ? "arrow" : "line";
    const how = fresh.every((x) => x.plain)
      ? "python-pptx: begin_connect(shape, side) and end_connect(shape, side), side 0 the top, 1 the left, 2 the bottom, 3 the right"
      : "a:stCxn and a:endCxn in its p:cNvCxnSpPr, each with the shape's id and the number of the connection site";
    return [{
      key: `unglued ${slideName(now, s)}`,
      at: slideName(now, s),
      seen: `${one ? `${what === "arrow" ? "an arrow" : "a line"} from one shape to another is` : `${fresh.length} ${what}s from one shape to another are`} joined to neither, where ${drew ? "those of the deck as it was" : `the deck's other ${what}s`} ${drew ? "were" : "are"} joined to theirs: once somebody moves a shape, ${one ? "it stays" : "they stay"} behind`,
      fix: `Join ${one ? "it" : "each"} to the two shapes it stands at (${how})`,
      rank: 2,
    }];
  });
}
