// Pieces of a slide that stand on one another as they were meant to, which a layout's faults name and nobody would
// mind: words whole on a card or a panel, with none of its own words under them; words whose line only, and none of
// their letters, reaches into what is beside them; words in the room of a chart or of SmartArt, whose ink nobody knows
// here; and pieces of a slide that works by clicks, which are not all seen at once. A fault is told where letters meet
// letters or what another piece draws, a picture its ink and a shape its outline, where a filled piece hides letters, and
// where some of a piece's words stand on a card and some do not, or run over its edge. Where a piece's face is not at
// hand, that has to hold in the fewest lines its own face may set it in too.
import type { Box } from "@agentic-office/types";
import { boundsIn, filledOf, holdsLine, intersect, type Drawn } from "@agentic-office/service/core/fit";
import { coverOf, type PieceModel } from "@agentic-office/service/core/pml";
import type { DrawnDeck } from "../drawn.ts";
import { inkOf, wordsIn } from "../onto-nothing.ts";
import { drawingsBehind, inkWhere, type Behind } from "../over.ts";
import { fadesOut } from "./deck-faded.ts";
import { leaves, type Piece, type Slide } from "./drawn-slide.ts";
import { inOwnFace } from "./own-face.ts";

/** Letters that meet by less than this, 0.03 in, are not seen to. */
const TOUCH = 27_432;
/** Words this much past a card's edge, 0.05 in, are still on it: a face's widths are known no closer. */
const EDGE = 45_720;

const letters = ({ model, extent }: Piece): Box[] => extent.words.map((line) => inkOf(line, wordsIn(model)));
const meet = (a: Box, b: Box): boolean => {
  const i = intersect(a, b);
  return i !== null && i.w > TOUCH && i.h > TOUCH;
};
const inside = (a: Box, b: Box): boolean =>
  a.x >= b.x - EDGE && a.y >= b.y - EDGE && a.x + a.w <= b.x + b.w + EDGE && a.y + a.h <= b.y + b.h + EDGE;

/** Whether some of the lines reach onto the box, and not all of them stand on it whole. */
const crosses = (lines: readonly Box[], box: Box): boolean =>
  lines.some((l) => meet(l, box)) && !lines.every((l) => inside(l, box));

/** What a viewer sees the edge of: a filled piece's box, or one with an outline. */
const edgeOf = ({ model, extent }: Piece): Box | null => (extent.opaque || model.outline ? extent.box : null);

/** Frames of which only the program that draws them knows where their ink lies. */
const UNREAD: ReadonlySet<string> = new Set(["chart", "smartart", "ole"]);
/** Whether two pieces meet in such a frame's room, as words set in it do: a chart in front of words may hide them. */
const inUnread = (front: Piece, back: Piece): boolean =>
  (UNREAD.has(back.model.kind) && !front.extent.opaque) || (UNREAD.has(front.model.kind) && front.model.kind !== "chart");

/** Whether a line's letters reach what a piece draws: the ink of its picture, its outline, else its box. */
function reaches(l: Box, { model, extent }: Piece, ink: DrawnDeck["ink"]): boolean {
  if (!meet(l, extent.box)) return false;
  if (model.kind === "picture") return inkWhere(model, ink).meets(l.x + TOUCH, l.x + l.w - TOUCH, l.y + TOUCH, l.y + l.h - TOUCH) !== null;
  const drawn = extent.drawn();
  const within = drawn === null ? l : boundsIn(drawn, l);
  return within !== null && meet(within, l);
}

/** Whether a viewer sees a fault where the two meet; null where only what they draw could say, as for a turned piece. */
function seen(front: Piece, back: Piece, ink: DrawnDeck["ink"]): boolean | null {
  const [f, b] = [front.extent, back.extent];
  if (inUnread(front, back)) return false;
  const [over, under] = [letters(front), letters(back)];
  if (over.some((l) => under.some((u) => meet(l, u)))) return true;
  // Of a table, or of a turned piece's words, the lines are not known.
  const known = [front, back].every(({ extent: e }, k) => e.text === null || [over, under][k]?.length !== 0);
  const meets = over.some((l) => reaches(l, back, ink)) || under.some((l) => reaches(l, front, ink));
  if (known && over.length + under.length > 0 && !meets) return false;
  if (f.content || b.content || f.turned || b.turned || f.drawn() !== null || b.drawn() !== null) return null;
  if (f.opaque && under.some((u) => meet(u, f.box))) return true;
  const [card, frame] = [edgeOf(back), edgeOf(front)];
  return (card !== null && crosses(over, card)) || (frame !== null && crosses(under, frame));
}

/** As many alike, each at one place of a card of its own, are set so on purpose: a number on the corner of each. */
const ALIKE = 3;
const near = (a: number, b: number): boolean => Math.abs(a - b) <= EDGE;
const isLike = (a: Piece, b: Piece): boolean => a.model.kind === b.model.kind && a.model.geometry === b.model.geometry;
/** How far a piece stands from each corner of a card. */
const cornersOf = ({ extent: { box: a } }: Piece, { extent: { box: b } }: Piece): (readonly [number, number])[] =>
  [0, 1].flatMap((right) => [0, 1].map((foot) => [a.x - b.x - right * b.w, a.y - b.y - foot * b.h] as const));

/** Whether a piece stands on the edge of a card, over none of its words, as others like it do on the edges of theirs. */
function isPattern(front: Piece, back: Piece, all: readonly Piece[]): boolean {
  if (letters(back).some((l) => meet(l, front.extent.box))) return false;
  const own = cornersOf(front, back);
  const alike = all.filter((p) => isLike(p, front) && near(p.extent.box.w, front.extent.box.w) && near(p.extent.box.h, front.extent.box.h));
  const cards = all.filter((p) => isLike(p, back) && !alike.includes(p));
  return own.some(([x, y], corner) => {
    const on = cards.filter((c) => alike.some((p) => {
      const [dx, dy] = cornersOf(p, c)[corner] ?? [Infinity, Infinity];
      return near(dx, x) && near(dy, y);
    }));
    return on.length >= ALIKE;
  });
}

/** The most a disc that marks a point measures, 0.32 in, and the letters it holds. */
const DISC = 292_608;
const SIGNS = 3;
/** Whether a small disc with a number or none stands on an edge over none of the words there, as a step's or a line's end is marked. */
const isMark = (front: Piece, back: Piece): boolean =>
  front.model.geometry === "ellipse" &&
  Math.max(front.extent.box.w, front.extent.box.h) <= DISC &&
  wordsIn(front.model).trim().length <= SIGNS &&
  !letters(back).some((l) => meet(l, front.extent.box));

/** Whether a filled shape stands across an edge of what is behind it, over none of its words, as a row of others like it does: parts that join two layers. */
function inRow(front: Piece, back: Piece, all: readonly Piece[]): boolean {
  const { box: b } = back.extent;
  const over = ({ extent: { box: a } }: Piece): boolean[] =>
    [[a.y, a.h, b.y, b.h, a.x, a.w, b.x, b.w], [a.x, a.w, b.x, b.w, a.y, a.h, b.y, b.h]].flatMap(([p = 0, l = 0, q = 0, m = 0, r = 0, w = 0, t = 0, v = 0]) =>
      [q, q + m].map((edge) => p < edge && p + l > edge && r >= t - EDGE && r + w <= t + v + EDGE));
  if (!front.extent.opaque || front.model.kind !== "shape" || letters(back).some((l) => meet(l, front.extent.box))) return false;
  const row = all.filter((p) => isLike(p, front) && p.extent.opaque);
  return over(front).some((is, edge) => is && row.filter((p) => over(p)[edge]).length >= ALIKE);
}

/** Whether a box ran past no edge of a panel in the slide as it was, both with an edge that a viewer sees, and does now. */
function slid(front: string, back: string, was: Slide | null, now: Slide): boolean {
  const boxes = [was, now].map((s) => [front, back].map((a) => {
    const [own, ...more] = s?.at.has(a) === true ? leaves(s.fit, s.at.get(a) ?? []) : [];
    return own === undefined || more.length > 0 ? null : edgeOf(own);
  }));
  const [stood, stands] = boxes.map(([a, b]) => (a == null || b == null ? null : inside(a, b)));
  return stood === true && stands === false;
}

const FRONT = /^(?:⚑ )?in front of .*?\{([a-z0-9]+)\}/u;
const UNDER = /^(?:⚑ )?words under \{([a-z0-9]+)\}/u;
const BAND = /past the foot of the band they are drawn on, \{([a-z0-9]+)\}/u;
const OVER = /^(?:⚑ )?words over (the (?:layout|master)'s \w+)/u;

/** A fault of one piece with another. */
const MEETS = /^(?:⚑ )?(?:in front of|words under|words over) |past the foot of the band/u;

/** Whether a filled piece drawn between the two hides all of the place where they meet, as the disc under a number does the line behind it. */
function hiddenBetween(front: Piece, back: Piece, all: readonly Piece[]): boolean {
  const [from, to] = [all.findIndex((p) => p.model === back.model), all.findIndex((p) => p.model === front.model)];
  const place = front.extent.extent === null || back.extent.extent === null ? null : intersect(front.extent.extent, back.extent.extent);
  return place !== null && covered(place, all.slice(from + 1, to));
}

/** Whether words that cross an edge of a panel go on over others beside it, as a label over two fields of a matrix does. */
function onPanels(front: Piece, back: Piece, all: readonly Piece[]): boolean {
  if (front.extent.opaque || letters(back).length > 0 || !back.extent.opaque) return false;
  const panels = all.filter((p) => p.extent.opaque && !p.extent.content && p.extent.text === null && p.extent.drawn() === null).map((p) => p.extent.box);
  return letters(front).every((l) => {
    const on = panels.filter((b) => meet(l, b) && b.y - EDGE <= l.y && b.y + b.h + EDGE >= l.y + l.h).toSorted((a, b) => a.x - b.x);
    return on.reduce<number>((x, b) => (b.x <= x + EDGE ? Math.max(x, b.x + b.w) : x), l.x) + EDGE >= l.x + l.w;
  });
}

/** Whether two pieces, by their anchors, stand on one another as they were meant to. */
export function pairMeant(d: DrawnDeck, s: Slide, front: string, back: string): boolean {
  const [f, b] = [s.at.get(front), s.at.get(back)];
  if (f === undefined || b === undefined) return false;
  const all = leaves(s.fit, []);
  const ways = (p: Piece): Piece[] => [p, ...inOwnFace(s, p)];
  const clear = (x: Piece, y: Piece): boolean => ways(x).some((v) => ways(y).some((w) => seen(v, w, d.ink) === false));
  return leaves(s.fit, f).every((x) => leaves(s.fit, b).every((y) => clear(x, y) || isMark(x, y) || hiddenBetween(x, y, all) || onPanels(x, y, all) || isPattern(x, y, all) || inRow(x, y, all)));
}

/** What a layout's shape fills of its box, as a wedge does in a corner; null where that is all of it, or not known. */
const wedgeOf = (p: PieceModel): Drawn | null =>
  filledOf(p, { x: 0, y: 0, w: p.box.w, h: p.box.h }, { a: 1, b: 0, c: 0, d: 1, e: p.box.x, f: p.box.y });

/** Whether a filled piece of the slide's own covers the place, which nothing of the layout then shows through. */
const covered = (place: Box, pieces: readonly Piece[]): boolean =>
  pieces.some(({ extent }) => {
    if (!extent.opaque || extent.content) return false;
    const drawn = extent.drawn();
    return drawn === null ? inside(place, extent.box) : holdsLine(drawn, place);
  });

/** Whether a drawing has no edge that words could run over: it fades out, or what is behind it shows through. */
const isSheer = ({ fill }: PieceModel): boolean => fill === "gradient" || (typeof fill === "object" && coverOf(fill) < 1);

/** Whether some of the lines reach onto what the layout's or the master's drawing shows there, and not all stand on it. */
function crossesDrawing(lines: readonly Box[], { box, piece }: Behind, own: readonly Piece[]): boolean {
  if (isSheer(piece)) return false;
  if (piece.kind === "picture" || piece.rotation !== 0 || piece.flipH || piece.flipV) return crosses(lines, box);
  const wedge = wedgeOf(piece);
  const shown = lines.map((l) => (wedge === null ? intersect(l, box) : boundsIn(wedge, l)));
  const meets = shown.some((i) => i !== null && i.w > TOUCH && i.h > TOUCH && !covered(i, own));
  return meets && !lines.every((l) => (wedge === null ? inside(l, box) : holdsLine(wedge, l)));
}

/** Whether a piece's words stand clear of each such drawing of the layout or the master, or whole on it. */
function panelMeant(d: DrawnDeck, s: Slide, own: string, what: string): boolean {
  const path = s.at.get(own);
  if (path === undefined) return false;
  const lines = leaves(s.fit, path).flatMap(letters);
  const pieces = leaves(s.fit, []);
  return lines.length > 0 && drawingsBehind(d.deck, s.fit.slide, d.ink).every((x) => x.what !== what || !crossesDrawing(lines, x, pieces));
}

/** A fault as a slide's file in the folder shows it: the slide's anchor, its key, `own>other` for two pieces, and its words. */
interface Shown {
  readonly anchor: string;
  readonly key: string;
  readonly text: string;
}

/** Whether a fault of the laid-out deck is one that its slide was meant to show. `wasAt`: a slide of the deck as it was. */
export function meantIn(d: DrawnDeck, slideAt: (anchor: string) => Slide | null, wasAt: (anchor: string) => Slide | null): (f: Shown) => boolean {
  return (f) => {
    const s = slideAt(f.anchor);
    if (s?.clicks === true && MEETS.test(f.text)) return true;
    const own = f.key.split(">")[0] ?? "";
    if (s === null) return false;
    const [on, by, band, what] = [FRONT, UNDER, BAND, OVER].map((r) => r.exec(f.text)?.[1]);
    if (on !== undefined) return pairMeant(d, s, own, on) && !slid(own, on, wasAt(f.anchor), s);
    if (by !== undefined) return pairMeant(d, s, by, own);
    if (band !== undefined) return fadesOut(d, s, band) || pairMeant(d, s, own, band);
    return what !== undefined && panelMeant(d, s, own, what);
  };
}
