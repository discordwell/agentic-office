// Overlap and off-slide (the bench's own code). Pieces compare at one level: the slide's top level, a group counting
// as one piece, and each group's members among themselves. Two pieces overlap when their extents intersect by more
// than 0.05 in on both axes and the intersection meets the text extent of either, or both are content pieces. Never
// flagged: an empty placeholder, a piece against a picture or shape at the back that covers more than 90% of the
// slide, and a group member with no fill in front of a picture or shape of its own group, such as a callout's text on
// its own fill (as the core reads it). A piece is off the slide when its box passes an edge by more than 0.01 in.
import type { DeckRead, SlideRead } from "../reader/index.ts";
import type { GBox } from "../inherit/index.ts";
import { slideGeometry, type PieceGeometry } from "./extent.ts";

export const OVERLAP_MIN = 45_720;
export const OFF_SLIDE_MIN = 9_144;

export interface OverlapFlag {
  /** The piece behind and the piece in front, by spTree path. */
  readonly back: readonly number[];
  readonly front: readonly number[];
  /** The front piece is opaque and over the back piece's text. */
  readonly covers: boolean;
  /** Either piece is turned, so its extent is a bounding box. */
  readonly approximate: boolean;
}

export interface OffSlideFlag {
  readonly path: readonly number[];
  /** The edges passed, each with its amount in EMU. */
  readonly sides: readonly {
    readonly side: "left" | "top" | "right" | "bottom";
    readonly by: number;
  }[];
  /** Wholly off the slide. */
  readonly wholly: boolean;
}

export function intersect(a: GBox | null, b: GBox | null): GBox | null {
  if (a === null || b === null) return null;
  const x = Math.max(a.x, b.x);
  const y = Math.max(a.y, b.y);
  const w = Math.min(a.x + a.w, b.x + b.w) - x;
  const h = Math.min(a.y + a.h, b.y + b.h) - y;
  return w > 0 && h > 0 ? { x, y, w, h } : null;
}

const meets = (a: GBox | null, b: GBox | null): boolean => intersect(a, b) !== null;

function background(g: PieceGeometry, slide: { cx: number; cy: number }): boolean {
  if (g.box === null || !(g.piece.kind === "picture" || g.piece.kind === "shape")) return false;
  const on = intersect(g.box, { x: 0, y: 0, w: slide.cx, h: slide.cy });
  return on !== null && on.w * on.h > 0.9 * slide.cx * slide.cy;
}

function pair(
  back: PieceGeometry,
  front: PieceGeometry,
  size: { cx: number; cy: number },
  members: boolean,
): OverlapFlag | null {
  if (back.emptyPlaceholder || front.emptyPlaceholder || background(back, size)) return null;
  const backdrop = back.piece.kind === "picture" || back.piece.kind === "shape";
  if (members && backdrop && !front.opaque) return null;
  const hit = intersect(back.extent, front.extent);
  if (hit === null || hit.w <= OVERLAP_MIN || hit.h <= OVERLAP_MIN) return null;
  if (
    !(
      meets(hit, back.textExtent) ||
      meets(hit, front.textExtent) ||
      (back.content && front.content)
    )
  )
    return null;
  return {
    back: back.path,
    front: front.path,
    covers: front.opaque && meets(hit, back.textExtent),
    approximate: back.turned || front.turned,
  };
}

function level(
  list: readonly PieceGeometry[],
  size: { cx: number; cy: number },
  members = false,
): OverlapFlag[] {
  const out: OverlapFlag[] = [];
  list.forEach((back, i) => {
    for (const front of list.slice(i + 1)) {
      const f = pair(back, front, size, members);
      if (f !== null) out.push(f);
    }
  });
  return [
    ...out,
    ...list.flatMap((g) => (g.members.length > 0 ? level(g.members, size, true) : [])),
  ];
}

export function overlaps(
  deck: DeckRead,
  slide: SlideRead,
  geometry: readonly PieceGeometry[] = slideGeometry(deck, slide),
): OverlapFlag[] {
  return level(geometry, deck.size);
}

function offOne(g: PieceGeometry, size: { cx: number; cy: number }): OffSlideFlag | null {
  const b = g.box;
  if (b === null) return null;
  const sides: OffSlideFlag["sides"][number][] = [];
  if (-b.x > OFF_SLIDE_MIN) sides.push({ side: "left", by: -b.x });
  if (-b.y > OFF_SLIDE_MIN) sides.push({ side: "top", by: -b.y });
  if (b.x + b.w - size.cx > OFF_SLIDE_MIN) sides.push({ side: "right", by: b.x + b.w - size.cx });
  if (b.y + b.h - size.cy > OFF_SLIDE_MIN) sides.push({ side: "bottom", by: b.y + b.h - size.cy });
  if (sides.length === 0) return null;
  const wholly = b.x >= size.cx || b.y >= size.cy || b.x + b.w <= 0 || b.y + b.h <= 0;
  return { path: g.path, sides, wholly };
}

/** Every piece past an edge, members of groups included. */
export function offSlide(
  deck: DeckRead,
  slide: SlideRead,
  geometry: readonly PieceGeometry[] = slideGeometry(deck, slide),
): OffSlideFlag[] {
  const all = (list: readonly PieceGeometry[]): PieceGeometry[] =>
    list.flatMap((g) => [g, ...all(g.members)]);
  return all(geometry).flatMap((g) => {
    const f = offOne(g, deck.size);
    return f === null ? [] : [f];
  });
}
