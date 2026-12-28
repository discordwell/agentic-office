// Words that a picture or a filled shape drawn in front of them covers, on the line of the piece whose words they are:
// each such piece in front, where it meets the words' lines, and what clears it: the line that holds its place in the
// drawing order moved above this one, which draws it behind (a member's group's line, as a member's line cannot leave
// its group), this box narrowed, or the piece moved. A picture covers where its pixels are not see-through, so a
// code's opaque white border covers and a logo's clear padding does not; a picture whose pixels cannot be read is not
// named. A piece turned or flipped, or in a group that is, covers by its own outline, not by the box around it, and so
// does one whose geometry fills less than its box, as a circle or a wheel's wedge. The engine's overlap flag names a
// cover of 0.05 in or more, on the piece in front; this names the ones it leaves, which cut off the ends of letters all
// the same.
import type { Box } from "@agentic-office/types";
import {
  apply,
  boundsIn,
  boundsOf,
  frameOf,
  groupsOf,
  intersect,
  invert,
  type OverlapFlag,
  type PieceExtent,
  type Point,
} from "@agentic-office/service/core/fit";
import type { PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import { cropped, shareOf } from "./behind.ts";
import type { MeanColour, Share } from "./ink.ts";
import { inked } from "./over.ts";

/** A cover narrower than this, 0.005 in, prints as 0.00 in and cuts nothing a viewer sees. */
const TOUCH = 4_572;
/** The share of a line's height a cover must reach into, so a cover of its leading alone is not one. */
const INTO = 0.25;
/** The share of a picture's pixels under the words that must be drawn, so a stray antialiased pixel is not a cover. */
const DRAWN = 0.02;
const inch = (emu: number): string => (Math.round(emu / 9_144) / 100).toFixed(2);

/** A piece in drawing order: the piece, its spTree path and the fit's extent of it. */
type Placed = readonly [PieceModel, readonly number[], PieceExtent | undefined];

export interface UnderCtx {
  readonly slide: SlideModel;
  /** The slide's pieces in drawing order, back to front, members after their group. */
  readonly all: readonly Placed[];
  readonly flags: readonly OverlapFlag[];
  /** An image part's mean colour over a region, with the share of it drawn; null for one that cannot be read. */
  readonly pixels: (part: string) => MeanColour | null;
  readonly anchorOf: (p: PieceModel) => string | null;
}

const within = (path: readonly number[], of: readonly number[]): boolean =>
  of.every((x, k) => path[k] === x);

/** Whether the front piece draws over `share` of its image: a picture where its pixels are not see-through. */
function draws(c: UnderCtx, q: PieceModel, share: Share): boolean {
  if (q.kind !== "picture") return true;
  const media = q.picture?.media;
  const mean = media == null ? null : c.pixels(media);
  return mean !== null && (mean(share)?.cover ?? 0) >= DRAWN;
}

/** The part of a convex outline inside a box, by its edges in turn. */
function clipped(outline: readonly Point[], b: Box): Point[] {
  const sides: ((p: Point) => number)[] = [
    (p) => p[0] - b.x,
    (p) => b.x + b.w - p[0],
    (p) => p[1] - b.y,
    (p) => b.y + b.h - p[1],
  ];
  return sides.reduce<Point[]>(
    (pts, inside) => {
      const out: Point[] = [];
      pts.forEach((p, k) => {
        const q = pts[(k + 1) % pts.length] ?? p;
        const [a, z] = [inside(p), inside(q)];
        if (a >= 0) out.push(p);
        if (a >= 0 !== z >= 0) {
          const t = a / (a - z);
          out.push([p[0] + t * (q[0] - p[0]), p[1] + t * (q[1] - p[1])]);
        }
      });
      return out;
    },
    [...outline],
  );
}

/** Where a front piece meets one line of words, and the share of its image there. */
type Meet = { readonly cut: Box; readonly share: Share } | null;

/** The bounds of what a piece draws on a line, by its own geometry; of what its box or sides hold there, for a rectangle. */
function cutOf(q: PieceModel, f: PieceExtent, line: Box, held: Box | null): Box | null {
  const drawn = held === null || (q.geometry ?? "rect") === "rect" ? null : f.drawn();
  return drawn === null ? held : boundsIn(drawn, line);
}

/**
 * How the front piece meets a line: by its box, or, turned or flipped itself or by a group, by its outline, the share
 * of its image read through the inverse of its frame's map.
 */
function meetOf(
  c: UnderCtx,
  q: PieceModel,
  at: readonly number[],
  f: PieceExtent,
): { readonly box: Box; readonly meet: (line: Box) => Meet } {
  const turned =
    q.rotation !== 0 || groupsOf(c.slide, at).some((g) => g.rot !== 0 || g.flipH || g.flipV);
  if (!turned)
    return {
      box: f.box,
      meet: (line: Box): Meet => {
        const cut = cutOf(q, f, line, intersect(line, f.box));
        return cut === null ? null : { cut, share: shareOf(cut, f.box, q) };
      },
    };
  const frame = frameOf(c.slide, at, q);
  const corners: Point[] = [
    [0, 0],
    [frame.w, 0],
    [frame.w, frame.h],
    [0, frame.h],
  ];
  const outline = corners.map((p) => apply(frame.toSlide, p));
  const back = invert(frame.toSlide);
  return {
    box: boundsOf(outline),
    meet: (line: Box): Meet => {
      const part = clipped(outline, line);
      const cut = part.length < 3 ? null : cutOf(q, f, line, boundsOf(part));
      if (cut === null) return null;
      const local = boundsOf(part.map((p) => apply(back, p)));
      const [w, h] = [frame.w || 1, frame.h || 1];
      const share = {
        x0: local.x / w,
        x1: (local.x + local.w) / w,
        y0: local.y / h,
        y1: (local.y + local.h) / h,
      };
      return { cut, share: cropped(share, q) };
    },
  };
}

/** The line that holds a piece's place in the drawing order beside another's: itself, or a group it is in. */
function beside(front: readonly number[], back: readonly number[]): readonly [number[], number[]] {
  let k = 0;
  while (k < front.length - 1 && k < back.length - 1 && front[k] === back[k]) k++;
  return [front.slice(0, k + 1), back.slice(0, k + 1)];
}

/** The fact for one piece in front: where it covers the lines, and the moves that clear it. */
function factOf(
  names: { readonly name: string; readonly order: string },
  own: Box,
  q: Box,
  hits: readonly Box[],
  lines: readonly Box[],
): string {
  const { name, order } = names;
  const least = (f: (b: Box) => number, bs: readonly Box[]): number => Math.min(...bs.map(f));
  const most = (f: (b: Box) => number, bs: readonly Box[]): number => Math.max(...bs.map(f));
  const [x0, x1] = [least((b) => b.x, hits), most((b) => b.x + b.w, hits)];
  const [y0, y1] = [least((b) => b.y, hits), most((b) => b.y + b.h, hits)];
  const [l0, l1] = [least((b) => b.x, lines), most((b) => b.x + b.w, lines)];
  const [t0, t1] = [least((b) => b.y, lines), most((b) => b.y + b.h, lines)];
  const moves = [
    { side: "right", by: l1 - q.x },
    { side: "left", by: q.x + q.w - l0 },
    { side: "down", by: t1 - q.y },
    { side: "up", by: q.y + q.h - t0 },
  ].sort((a, b) => a.by - b.by);
  const move = moves[0] ?? { side: "right", by: 0 };
  // Narrowed from the side the piece in front comes in from, past the whole box, which then clears it at any wrap.
  const narrow =
    q.x > l0 && q.x + q.w >= l1
      ? `narrowing this box ${inch(own.x + own.w - q.x)} in from the right or `
      : q.x <= l0 && q.x + q.w < l1
        ? `narrowing this box ${inch(q.x + q.w - own.x)} in from the left or `
        : "";
  const at = `x ${inch(x0)} y ${inch(y0)} w ${inch(x1 - x0)} h ${inch(y1 - y0)}`;
  return `words under ${name}, drawn in front of them at ${at}; ${order} draws it behind them, and ${narrow}moving ${name} ${move.side} ${inch(move.by)} in clears it`;
}

/** How the fact names the piece in front, and the line to move above which line, each by its anchor. */
function namesOf(c: UnderCtx, front: readonly number[], back: readonly number[], q: PieceModel) {
  const name = (p: PieceModel | undefined): string => {
    const a = p === undefined ? null : c.anchorOf(p);
    return a === null ? "another piece" : `{${a}}`;
  };
  const at = (path: readonly number[]): PieceModel | undefined =>
    c.all.find(([, p]) => p.join() === path.join())?.[0];
  const [mover, under] = beside(front, back);
  const self = name(q);
  const line =
    mover.length === front.length
      ? `the line of ${self}`
      : `the line of ${name(at(mover))}, the group that holds ${self},`;
  const above = under.length === back.length ? "this one" : `the line of ${name(at(under))}`;
  return { name: self, order: `${line} moved above ${above}` };
}

/**
 * The facts of the piece at `i` of the slide's drawing order for each picture or filled shape in front of its words
 * that covers them, one the engine's overlap flag does not already name.
 */
export function underFacts(c: UnderCtx, i: number): string[] {
  const [, path, e] = c.all[i] ?? [];
  const lines = e?.words ?? [];
  if (e === undefined || path === undefined || lines.length === 0) return [];
  return c.all.slice(i + 1).flatMap(([q, at, f]): string[] => {
    if (f === undefined || q.kind === "group" || f.emptyPlaceholder) return [];
    if (!inked(q)) return [];
    const named = c.flags.some((g) => g.covers && within(at, g.front) && within(path, g.back));
    if (named) return [];
    const { box, meet } = meetOf(c, q, at, f);
    const hits = lines.flatMap((line) => {
      const m = meet(line);
      return m !== null && m.cut.w > TOUCH && m.cut.h > INTO * line.h && draws(c, q, m.share)
        ? [m.cut]
        : [];
    });
    return hits.length === 0 ? [] : [factOf(namesOf(c, at, path, q), e.box, box, hits, lines)];
  });
}
