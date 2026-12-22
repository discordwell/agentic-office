// Words drawn over a picture or a filled shape that the slide's layout or master draws behind it, or nearer above its
// ink than PowerPoint's lines may fall from this layout. The engine's overlap flags compare a slide's own pieces only,
// so they do not name a slide's text run onto a band its master draws. A piece's line names each such drawing, where
// its ink meets the words', and the move that clears it, or the size when the slide leaves no room for the move, unless
// the layout puts the piece's own placeholder over that drawing too (a title on a header band is the design).
import type { Box } from "@agentic-office/types";
import { intersect, type PieceExtent } from "@agentic-office/service/core/fit";
import {
  layoutOf,
  masterOf,
  matchPlaceholder,
  type DeckModel,
  type PieceModel,
  type SlideModel,
} from "@agentic-office/service/core/pml";
import { inkRows, type Columns } from "./ink.ts";

/** The engine's own overlap threshold, 0.05 in on each axis; here, how far a line must reach across a drawing. */
const MIN = 45_720;
/**
 * How much lower than this layout PowerPoint may draw a line, 0.03 in. A line nearer than this above ink is a fault,
 * since PowerPoint may draw it on the ink.
 */
const DROP = 27_432;
const BACKGROUND_SHARE = 0.9;
/** Rounded before it is printed, so a drawing a few EMU left of the slide reads 0.00, not -0.00. */
const inch = (emu: number): string => (Math.round(emu / 9_144) / 100).toFixed(2);

interface Span {
  readonly top: number;
  readonly bottom: number;
}

/** Where a drawing's ink meets a band: the span of its columns that do, and their ink's top and bottom. */
export interface Meet extends Span {
  readonly x0: number;
  readonly x1: number;
}

export interface Drawing {
  readonly box: Box;
  /** "the master's picture", "the layout's shape". */
  readonly what: string;
  /** Its ink's top and bottom on the slide under x0..x1, or null where it draws nothing there. */
  readonly under: (x0: number, x1: number) => Span | null;
  /** Its ink under x0..x1 that reaches into y0..y1, or null where none does. */
  readonly meets: (x0: number, x1: number, y0: number, y1: number) => Meet | null;
}

/** Boxes each drawn whole, as a shape's fill or a piece's lines of words. */
export function boxesMeet(boxes: readonly Box[]): Drawing["meets"] {
  return (x0, x1, y0, y1) => {
    const hit = boxes.filter((b) => x1 > b.x && x0 < b.x + b.w && y1 > b.y && y0 < b.y + b.h);
    if (hit.length === 0) return null;
    return {
      x0: Math.max(x0, Math.min(...hit.map((b) => b.x))),
      x1: Math.min(x1, Math.max(...hit.map((b) => b.x + b.w))),
      top: Math.min(...hit.map((b) => b.y)),
      bottom: Math.max(...hit.map((b) => b.y + b.h)),
    };
  };
}

/** A piece drawn with ink a reader sees: a picture, or a shape with a fill of its own or its style's. */
export const inked = (p: PieceModel): boolean =>
  p.kind === "picture" ||
  ((p.kind === "shape" || p.kind === "text") &&
    p.fill !== "none" &&
    (p.fill !== "inherited" || (p.style?.fill ?? null) !== null));

/** A picture's ink, through its crop and flips; else, and for a shape, its frame's. */
export function inkWhere(
  p: PieceModel,
  ink: (part: string) => Columns | null,
): Pick<Drawing, "under" | "meets"> {
  const b = p.box;
  const frame = (x0: number, x1: number): Span | null =>
    x1 > b.x && x0 < b.x + b.w ? { top: b.y, bottom: b.y + b.h } : null;
  const media = p.picture?.media;
  const c = p.kind === "picture" && p.rotation === 0 && media != null ? ink(media) : null;
  if (c === null || p.picture === null) return { under: frame, meets: boxesMeet([b]) };
  const { crop } = p.picture;
  const [u0, u1, v0, v1] = [crop.l, 100_000 - crop.r, crop.t, 100_000 - crop.b].map(
    (v) => v / 100_000,
  ) as [number, number, number, number];
  const u = (x: number): number => {
    const f = Math.min(1, Math.max(0, (x - b.x) / b.w));
    return u0 + (p.flipH ? 1 - f : f) * (u1 - u0);
  };
  const g = (v: number): number => Math.min(1, Math.max(0, (v - v0) / (v1 - v0)));
  /** Shares of the image's height as a span on the slide. */
  const ys = (top: number, bottom: number): Span => {
    const [t, e] = p.flipV ? [1 - g(bottom), 1 - g(top)] : [g(top), g(bottom)];
    return { top: b.y + t * b.h, bottom: b.y + e * b.h };
  };
  const view = { c, u, ys, xOf: (share: number): number => xOfShare(p, u0, u1, share) };
  return {
    under: (x0, x1) => {
      if (frame(x0, x1) === null) return null;
      const [a, z] = [u(x0), u(x1)].sort((m, n) => m - n) as [number, number];
      const r = inkRows(c, a, z);
      return r === null ? null : ys(r.top, r.bottom);
    },
    meets: (x0, x1, y0, y1) => (frame(x0, x1) === null ? null : columnsMeet(view, x0, x1, y0, y1)),
  };
}

/** The slide's x of a share of the image's width, through the picture's crop and flip. */
function xOfShare(p: PieceModel, u0: number, u1: number, share: number): number {
  const f = (share - u0) / (u1 - u0);
  return p.box.x + (p.flipH ? 1 - f : f) * p.box.w;
}

/** The picture's image columns under x0..x1 whose ink reaches into y0..y1, as a span on the slide. */
function columnsMeet(
  v: {
    readonly c: Columns;
    readonly u: (x: number) => number;
    readonly ys: (top: number, bottom: number) => Span;
    readonly xOf: (share: number) => number;
  },
  x0: number,
  x1: number,
  y0: number,
  y1: number,
): Meet | null {
  const { c } = v;
  const [a, z] = [v.u(x0), v.u(x1)].sort((m, n) => m - n) as [number, number];
  const [from, to] = [Math.max(0, Math.floor(a * c.w)), Math.min(c.w - 1, Math.ceil(z * c.w) - 1)];
  let [lo, hi, top, bottom] = [c.w, -1, Infinity, -Infinity];
  for (let k = from; k <= to; k++) {
    const first = c.top[k] ?? -1;
    if (first < 0) continue;
    const s = v.ys(first / c.h, ((c.bottom[k] ?? first) + 1) / c.h);
    if (s.bottom <= s.top || s.bottom <= y0 || s.top >= y1) continue;
    [lo, hi] = [Math.min(lo, k), Math.max(hi, k)];
    [top, bottom] = [Math.min(top, s.top), Math.max(bottom, s.bottom)];
  }
  if (hi < 0) return null;
  const [xa, xz] = [v.xOf(lo / c.w), v.xOf((hi + 1) / c.w)].sort((m, n) => m - n) as [
    number,
    number,
  ];
  return { x0: Math.max(x0, xa), x1: Math.min(x1, xz), top, bottom };
}

/** One that a layout or a master draws, with the piece it is there. */
export interface Behind extends Drawing {
  readonly piece: PieceModel;
}

/** What the slide's layout and master draw behind its pieces, a background over most of the slide left out. */
export function drawingsBehind(
  deck: DeckModel,
  slide: SlideModel,
  ink: (part: string) => Columns | null,
): Behind[] {
  if (!slide.showMasterShapes) return [];
  const [master, layout] = [masterOf(deck, slide), layoutOf(deck, slide)];
  const area = deck.size.cx * deck.size.cy;
  const of = (ps: readonly PieceModel[], whose: string): Behind[] =>
    ps
      .filter((p) => !p.hidden && inked(p) && p.box.w > 0 && p.box.h > 0)
      .filter((p) => p.box.w * p.box.h <= BACKGROUND_SHARE * area)
      .map((p) => ({
        box: p.box,
        piece: p,
        what: `the ${whose}'s ${p.kind === "picture" ? "picture" : "shape"}`,
        ...inkWhere(p, ink),
      }));
  return [
    ...of(layout?.shapes ?? [], "layout"),
    ...(layout?.showMasterShapes === false ? [] : of(master?.shapes ?? [], "master")),
  ];
}

/** The box the layout, else the master, gives the piece's placeholder; null for a piece that is none. */
function placeholderBox(deck: DeckModel, slide: SlideModel, p: PieceModel): Box | null {
  if (p.placeholder === null) return null;
  const m = matchPlaceholder(layoutOf(deck, slide), masterOf(deck, slide), p.placeholder);
  return m.layout?.box ?? m.master?.box ?? null;
}

export const meets = (a: Box, b: Box): boolean => {
  const i = intersect(a, b);
  return i !== null && i.w > MIN && i.h > MIN;
};

/** How far the piece can move toward a side before it meets another piece of the slide or the slide's edge. */
function room(deck: DeckModel, slide: SlideModel, p: PieceModel, side: string): number {
  const b = p.box;
  const across = (q: Box): boolean =>
    side === "up" || side === "down"
      ? q.x < b.x + b.w - MIN && b.x < q.x + q.w - MIN
      : q.y < b.y + b.h - MIN && b.y < q.y + q.h - MIN;
  // A piece whose box holds this one's, its group or a panel behind it, moves with it or stays behind it.
  const holds = (q: Box): boolean =>
    q.x <= b.x && q.y <= b.y && q.x + q.w >= b.x + b.w && q.y + q.h >= b.y + b.h;
  const others = slide.pieces.filter(
    (q) => q !== p && !q.hidden && q.box.w > 0 && q.box.h > 0 && across(q.box) && !holds(q.box),
  );
  const gaps: Record<string, [number, (q: Box) => number | null]> = {
    up: [b.y, (q) => (q.y < b.y ? b.y - q.y - q.h : null)],
    down: [deck.size.cy - b.y - b.h, (q) => (q.y + q.h > b.y + b.h ? q.y - b.y - b.h : null)],
    left: [b.x, (q) => (q.x < b.x ? b.x - q.x - q.w : null)],
    right: [deck.size.cx - b.x - b.w, (q) => (q.x + q.w > b.x + b.w ? q.x - b.x - b.w : null)],
  };
  const [edge, gap] = gaps[side] ?? [0, () => null];
  return Math.max(0, Math.min(edge, ...others.flatMap((q) => gap(q.box) ?? [])));
}

const FREE: Record<string, string> = {
  up: "above it",
  down: "below it",
  left: "to its left",
  right: "to its right",
};

/** A line that holds words, against the drawing's ink under it. */
interface Hit {
  readonly line: Box;
  readonly ink: Span;
}

/**
 * The shortest move that clears the lines of the ink, toward the side the ink leaves free, a line kept DROP above ink
 * below it; when the piece has less room on that side, the size that clears it instead.
 */
function clearing(
  deck: DeckModel,
  slide: SlideModel,
  p: PieceModel,
  hits: readonly Hit[],
  d: Box,
): string {
  const most = (f: (h: Hit) => number): number => Math.max(...hits.map(f));
  const least = (f: (h: Hit) => number): number => Math.min(...hits.map(f));
  const [x0, x1] = [least((h) => h.line.x), most((h) => h.line.x + h.line.w)];
  const [y0, y1] = [least((h) => h.line.y), most((h) => h.line.y + h.line.h)];
  const [i0, i1] = [least((h) => h.ink.top), most((h) => h.ink.bottom)];
  const below = i0 + i1 > y0 + y1;
  const right = 2 * d.x + d.w > x0 + x1;
  const moves = [
    {
      side: below ? "up" : "down",
      by: below
        ? most((h) => h.line.y + h.line.h + DROP - h.ink.top)
        : most((h) => h.ink.bottom - h.line.y),
    },
    { side: right ? "left" : "right", by: right ? x1 - d.x : d.x + d.w - x0 },
  ].sort((a, b) => a.by - b.by);
  const { side, by } = moves[0] ?? { side: "up", by: 0 };
  return clears(deck, slide, p, side, by);
}

/** The move of `by` toward `side` that clears a fault; when the piece has less room there, the size that clears it. */
export function clears(
  deck: DeckModel,
  slide: SlideModel,
  p: PieceModel,
  side: string,
  by: number,
): string {
  const free = room(deck, slide, p, side);
  if (free >= by) return `${side} ${inch(by)} in clears it`;
  const smaller = "a smaller text size clears it";
  const both = inch(free) === "0.00" ? smaller : `${side} ${inch(free)} in and a smaller text size clear it`;
  // No ": " here: on a piece's line the words follow the facts after the first one.
  return `${side} ${inch(by)} in clears it, but it has ${inch(free)} in free ${FREE[side] ?? ""}, so ${both}`;
}

/** The fact for one drawing: its lines over its ink or nearer above it than DROP; null when none is. */
export function factFor(
  deck: DeckModel,
  slide: SlideModel,
  p: PieceModel,
  lines: readonly Box[],
  d: Drawing,
): string | null {
  const hits = lines.flatMap((line): Hit[] => {
    const across = Math.min(line.x + line.w, d.box.x + d.box.w) - Math.max(line.x, d.box.x);
    const ink = across > MIN ? d.under(line.x, line.x + line.w) : null;
    if (ink === null || line.y >= ink.bottom) return [];
    return line.y + line.h + DROP > ink.top ? [{ line, ink }] : [];
  });
  if (hits.length === 0) return null;
  const overs = hits.filter((h) => h.line.y + h.line.h > h.ink.top);
  const gap = Math.min(...hits.map((h) => h.ink.top - h.line.y - h.line.h));
  const what =
    overs.length > 0
      ? `words over ${d.what}, where the inks meet at ${meetOf(overs, d, true)}`
      : `words ${inch(gap)} in above ${d.what}, its ink under them at ${meetOf(hits, d, false)}, nearer than the ${inch(DROP)} in by which PowerPoint may draw a line lower than this folder puts it`;
  return `${what}, ${clearing(deck, slide, p, hits, d.box)}`;
}

/**
 * Where the lines meet the drawing's ink, not the drawing's whole frame: over it, where both inks lie; just above it,
 * its ink under them within DROP. A band's whole width would hide that the words meet only a stripe of its ink.
 */
function meetOf(hits: readonly Hit[], d: Drawing, over: boolean): string {
  const spans = hits.map(({ line, ink }) => {
    const bottom = line.y + line.h;
    const m = d.meets(line.x, line.x + line.w, line.y, bottom + (over ? 0 : DROP)) ?? {
      x0: Math.max(line.x, d.box.x),
      x1: Math.min(line.x + line.w, d.box.x + d.box.w),
      ...ink,
    };
    return over ? { ...m, top: Math.max(m.top, line.y), bottom: Math.min(m.bottom, bottom) } : m;
  });
  const [x0, x1] = [Math.min(...spans.map((s) => s.x0)), Math.max(...spans.map((s) => s.x1))];
  const [top, bottom] = [
    Math.min(...spans.map((s) => s.top)),
    Math.max(...spans.map((s) => s.bottom)),
  ];
  return `x ${inch(x0)} y ${inch(top)} w ${inch(x1 - x0)} h ${inch(bottom - top)}`;
}

/** Whether the layout puts the piece's own placeholder over the box too, so its line names no words there. */
export function inOwnPlace(deck: DeckModel, slide: SlideModel, p: PieceModel, box: Box): boolean {
  const own = placeholderBox(deck, slide, p);
  return own !== null && meets(own, box);
}

/** The facts a piece's line takes for its words over, or just above, what the layout or master draws. */
export function overFacts(
  deck: DeckModel,
  slide: SlideModel,
  p: PieceModel,
  e: PieceExtent,
  drawings: readonly Drawing[],
): string[] {
  const lines = e.words.length > 0 ? e.words : e.text === null ? [] : [e.text];
  if (lines.length === 0) return [];
  return drawings.flatMap((d) =>
    inOwnPlace(deck, slide, p, d.box) ? [] : (factFor(deck, slide, p, lines, d) ?? []),
  );
}
