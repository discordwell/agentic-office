// What the connectors that stand on a slide run through: a piece, or the words beside another connector, with the way
// round it where the two pieces have one, by the sides a person would then join them by. A connector's own words, a lane
// it goes over, a corner of a diamond's box, which the diamond leaves empty, and the marks of a timeline on its line are none.
import { chosen, pathOf, runsAlong, type Chosen } from "./choose.ts";
import { kindOf } from "./path.ts";
import type { Stood } from "./sites.ts";
import { seenBox, type Rect } from "./space.ts";
import { crosses, inTheWay, shownOn, wordless } from "./through.ts";
import type { Joined } from "./ties.ts";

export interface Crossing {
  readonly over: Stood;
  /** The sides that lead it clear of every piece and along no other connector; null where none do. */
  readonly round: Chosen | null;
}

/** The share of a shape's box at each side that its own outline leaves empty, as its text rectangle has it. */
const EMPTY: readonly (readonly [RegExp, number])[] = [
  [/^(?:diamond|flowChartDecision)$/u, 0.25],
  [/^(?:ellipse|flowChartConnector)$/u, 0.15],
];

/** Of a piece the connector joins, its middle alone: many shapes have a site inside their box. */
const OWN = 0.25;

function bodyOf(s: Stood, { start, end }: Joined): Rect {
  const { l, t, r, b } = seenBox(s.xfrm, s.groups);
  const own = s === start?.on || s === end?.on;
  const share = own ? OWN : (EMPTY.find(([is]) => is.test(s.piece.geometry ?? ""))?.[1] ?? 0);
  const [dx, dy] = [(r - l) * share, (b - t) * share];
  return { l: l + dx, t: t + dy, r: r - dx, b: b - dy };
}

/** How far off a line the middle of a mark that sits on it stands at most, in EMU. */
const ON = 18_288;

/**
 * Whether a piece is a mark on a line, as a timeline's are: a straight line between two shapes without words, which runs
 * through the middle of one more.
 */
function isMarkOn(s: Stood, line: Joined): boolean {
  const { start, end, path, c } = line;
  const [from, to] = [path[0], path.at(-1)];
  if (kindOf(c.piece.geometry) !== "straight" || start === null || end === null || from === undefined || to === undefined) return false;
  if (![s, start.on, end.on].every(({ piece }) => piece.kind === "shape" && wordless(piece))) return false;
  const { l, t, r, b } = seenBox(s.xfrm, s.groups);
  const [dx, dy] = [to[0] - from[0], to[1] - from[1]];
  return Math.abs(dx * ((t + b) / 2 - from[1]) - dy * ((l + r) / 2 - from[0])) <= ON * Math.hypot(dx, dy);
}

/** Each connector glued at both ends with the pieces it runs through; `words` those beside a connector, each with it. */
export function crossings(
  all: readonly Stood[],
  lines: readonly Joined[],
  words: ReadonlyMap<Stood, Joined>,
): Map<Joined, Crossing[]> {
  const out = new Map<Joined, Crossing[]>();
  const shown = shownOn(all);
  for (const line of lines) {
    const { start, end } = line;
    if (start === null || end === null) continue;
    const pieces = inTheWay(shown, [start.on, end.on]).filter((s) => words.get(s) !== line);
    const over = pieces.filter((s) => s.xfrm.rot % 90 === 0 && crosses(line.path, bodyOf(s, line)) && !isMarkOn(s, line));
    if (over.length === 0) continue;
    const drawnAs = kindOf(line.c.piece.geometry);
    const kind = drawnAs === "straight" ? "elbow" : drawnAs;
    const boxes = (beside: boolean): Rect[] => pieces.filter((s) => words.has(s) === beside).map((s) => seenBox(s.xfrm, s.groups));
    const others = lines.filter((x) => x !== line);
    const way = chosen({ on: start.on, side: null }, { on: end.on, side: null }, kind, {
      pieces: boxes(false),
      words: boxes(true),
      others,
    });
    const path = way === null ? [] : pathOf(kind, [start.on, way.start], [end.on, way.end]);
    const clear = !pieces.some((s) => crosses(path, bodyOf(s, line))) && !others.some((x) => runsAlong(path, x.path));
    const round = clear ? way : null;
    out.set(line, over.map((x) => ({ over: x, round })));
  }
  return out;
}
