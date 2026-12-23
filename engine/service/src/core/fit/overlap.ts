// Overlap and off-slide. Pieces are compared at one level: the slide's top level, a group counting as one piece, and
// the members of each group among themselves. Two pieces are flagged when their extents intersect by more than 0.05 in
// on both axes and the intersection meets the text extent of at least one of them, or both are content pieces. One that
// draws less than its extent, a wheel's wedge or a turned box, meets another where both draw over a square that wide.
// Never flagged: an empty placeholder, a piece against a picture or shape at the back that covers more than 90% of the
// slide, a piece wholly inside a wordless filled shape behind it, such as a step on its swimlane's band, and a group
// member with no fill in front of a picture or shape of its own group, such as a callout's text on its own fill. A
// wordless mark in front of a piece of its own group, as an icon beside a card's heading, meets that piece's lines, not
// the area round them. A group is compared by its members, so a piece in a gap between them is no overlap. The front piece covers when it is
// opaque and over the other's text.
import { wholeEmu, type Box, type Emu } from "@agentic-office/types";
import { drawnTogether, type Drawn } from "./outline.ts";

const OVERLAP_MIN = 45_720;
const OFF_SLIDE_MIN = 9_144;
const BACKGROUND_SHARE = 0.9;

export interface PieceExtent {
  readonly path: readonly number[];
  /** The piece's box on the slide, after autofit. */
  readonly box: Box;
  /** What overlap compares: the text's area, or the whole box; null for nothing to compare. */
  readonly extent: Box | null;
  /** What it draws where that is less than its extent, as a wedge, a turned box or a chart with no ground of its own; null where it draws all of it. */
  readonly drawn: () => Drawn | null;
  /** What a viewer sees of it: its extent, or its whole box when it draws an outline; null for nothing. */
  readonly ink: Box | null;
  /** The area its laid-out lines cover on the slide; null for none. */
  readonly text: Box | null;
  /** Each of its own lines that holds words, on the slide; empty for a table, a group or a turned piece. */
  readonly words: readonly Box[];
  /** A picture, chart, table or kept unit. */
  readonly content: boolean;
  /** A fill, a picture, a table or a kept unit, but no chart that has no ground of its own. */
  readonly opaque: boolean;
  /** A picture or a shape, which can be a background. */
  readonly backdrop: boolean;
  readonly emptyPlaceholder: boolean;
  /** Turned by other than a multiple of 90 degrees: its extent is a bounding box, so a flag on it is approximate. */
  readonly turned: boolean;
  readonly members: readonly PieceExtent[];
}

export interface OverlapFlag {
  readonly front: readonly number[];
  readonly back: readonly number[];
  readonly covers: boolean;
  readonly approximate: boolean;
}

export type Side = "left" | "top" | "right" | "bottom";
export interface OffSlide {
  readonly path: readonly number[];
  readonly sides: readonly { readonly side: Side; readonly by: Emu }[];
  /** Wholly outside the slide. */
  readonly wholly: boolean;
}

const spanned = (x: number, y: number, r: number, t: number): Box => ({
  x: wholeEmu(x),
  y: wholeEmu(y),
  w: wholeEmu(r - x),
  h: wholeEmu(t - y),
});

export function intersect(a: Box, b: Box): Box | null {
  const x = Math.max(a.x, b.x);
  const y = Math.max(a.y, b.y);
  const r = Math.min(a.x + a.w, b.x + b.w);
  const t = Math.min(a.y + a.h, b.y + b.h);
  return r > x && t > y ? spanned(x, y, r, t) : null;
}

export function union(boxes: readonly Box[]): Box | null {
  if (boxes.length === 0) return null;
  const x = Math.min(...boxes.map((b) => b.x));
  const y = Math.min(...boxes.map((b) => b.y));
  const r = Math.max(...boxes.map((b) => b.x + b.w));
  const t = Math.max(...boxes.map((b) => b.y + b.h));
  return spanned(x, y, r, t);
}

const meets = (i: Box, text: Box | null): boolean => text !== null && intersect(i, text) !== null;
/** Whether a part of a slide meets a piece's words: any of its lines where `lines`, else the area that holds them. */
const meetsWords = (i: Box, p: PieceExtent, lines: boolean): boolean =>
  lines && p.words.length > 0 ? p.words.some((line) => meets(i, line)) : meets(i, p.text);

/** A picture or shape behind more than 90% of the slide: a backdrop, never flagged and never in another piece's way. */
export function isBackground(p: PieceExtent, slide: { cx: number; cy: number }): boolean {
  return p.backdrop && p.box.w * p.box.h > BACKGROUND_SHARE * slide.cx * slide.cy;
}

/** Whether `a` holds all of `b`. */
const holds = (a: Box, b: Box): boolean =>
  b.x >= a.x && b.y >= a.y && b.x + b.w <= a.x + a.w && b.y + b.h <= a.y + a.h;

/** Whether `front` lies wholly on `back`, a filled shape with no words: a band or panel it stands on, no overlap. */
const onBand = (back: PieceExtent, front: PieceExtent): boolean =>
  back.backdrop &&
  !back.content &&
  back.opaque &&
  back.text === null &&
  back.extent !== null &&
  front.extent !== null &&
  holds(back.extent, front.extent);

/** A group's drawn pieces: its members, a member group's in turn; any other piece itself. */
const drawn = (p: PieceExtent): PieceExtent[] =>
  p.members.length === 0 ? [p] : p.members.flatMap(drawn);

/** Where two drawn pieces meet by more than the minimum on both axes, over either's words or both content. */
function meeting(back: PieceExtent, front: PieceExtent, lines: boolean): Box[] {
  if (back.extent === null || front.extent === null || onBand(back, front)) return [];
  const i = intersect(back.extent, front.extent);
  if (i === null || i.w <= OVERLAP_MIN || i.h <= OVERLAP_MIN) return [];
  const counts = (b: Box): boolean =>
    meetsWords(b, back, lines) || meets(b, front.text) || (back.content && front.content);
  return counts(i) ? drawnTogether(back.drawn(), front.drawn(), i, OVERLAP_MIN).filter(counts) : [];
}

function pair(
  back: PieceExtent,
  front: PieceExtent,
  slide: { cx: number; cy: number },
  members: boolean,
): OverlapFlag | null {
  if (back.extent === null || front.extent === null) return null;
  if (back.emptyPlaceholder || front.emptyPlaceholder || isBackground(back, slide)) return null;
  if (members && back.backdrop && !front.opaque) return null;
  // A group is drawn as its members: a piece in a gap between them meets nothing.
  const byLine = (f: PieceExtent): boolean => members && f.text === null;
  const hits = drawn(back).flatMap((b) =>
    drawn(front).flatMap((f) => meeting(b, f, byLine(f)).map((i) => ({ b, f, i }))),
  );
  if (hits.length === 0) return null;
  return {
    front: front.path,
    back: back.path,
    covers: hits.some((h) => h.f.opaque && meetsWords(h.i, h.b, byLine(h.f))),
    approximate: back.turned || front.turned,
  };
}

/** The flags among the pieces of one level, back to front, then among each group's members. */
export function overlaps(
  level: readonly PieceExtent[],
  slide: { cx: number; cy: number },
  members = false,
): OverlapFlag[] {
  const out: OverlapFlag[] = [];
  for (const [i, back] of level.entries())
    for (const front of level.slice(i + 1)) {
      const f = pair(back, front, slide, members);
      if (f !== null) out.push(f);
    }
  for (const p of level) if (p.members.length > 0) out.push(...overlaps(p.members, slide, true));
  return out;
}

/** The top-level pieces past the slide's edge by more than 0.01 in, with each side and its amount. */
export function offSlide(
  level: readonly PieceExtent[],
  slide: { cx: number; cy: number },
): OffSlide[] {
  const out: OffSlide[] = [];
  for (const p of level) {
    const b = p.box;
    if (b.w === 0 && b.h === 0) continue;
    const by: readonly [Side, number][] = [
      ["left", 0 - b.x],
      ["top", 0 - b.y],
      ["right", b.x + b.w - slide.cx],
      ["bottom", b.y + b.h - slide.cy],
    ];
    const sides = by
      .filter(([, n]) => n > OFF_SLIDE_MIN)
      .map(([side, n]) => ({ side, by: wholeEmu(n) }));
    if (sides.length === 0) continue;
    const wholly = b.x >= slide.cx || b.y >= slide.cy || b.x + b.w <= 0 || b.y + b.h <= 0;
    out.push({ path: p.path, sides, wholly });
  }
  return out;
}
