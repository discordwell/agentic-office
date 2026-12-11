// Words that a picture or a filled shape drawn in front of them covers, on the line of the piece whose words they are:
// each such piece in front, where it meets the words' lines, and what clears it: its line moved above this one, which
// draws it behind, this box narrowed, or the piece moved. A picture covers where its pixels are not see-through, so a
// code's opaque white border covers and a logo's clear padding does not; a picture whose pixels cannot be read covers
// its frame. The engine's overlap flag names a cover of 0.05 in or more, on the piece in front; this names the ones it
// leaves, which cut off the ends of letters all the same.
import type { Box } from "@agentic-office/types";
import { intersect, type OverlapFlag, type PieceExtent } from "@agentic-office/service/core/fit";
import type { PieceModel } from "@agentic-office/service/core/pml";
import { shareOf } from "./behind.ts";
import type { MeanColour } from "./ink.ts";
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
  /** The slide's pieces in drawing order, back to front, members after their group. */
  readonly all: readonly Placed[];
  readonly flags: readonly OverlapFlag[];
  /** An image part's mean colour over a region, with the share of it drawn; null for one that cannot be read. */
  readonly pixels: (part: string) => MeanColour | null;
  readonly anchorOf: (p: PieceModel) => string | null;
}

const within = (path: readonly number[], of: readonly number[]): boolean =>
  of.every((x, k) => path[k] === x);

/** Whether the front piece draws over `area`, part of its frame `box`. */
function draws(c: UnderCtx, q: PieceModel, box: Box, area: Box): boolean {
  const media = q.kind === "picture" ? q.picture?.media : undefined;
  const mean = media == null ? null : c.pixels(media);
  if (mean === null) return true;
  return (mean(shareOf(area, box, q))?.cover ?? 0) >= DRAWN;
}

/** The fact for one piece in front: where it covers the lines, and the moves that clear it. */
function factOf(
  name: string,
  own: Box,
  q: Box,
  hits: readonly Box[],
  lines: readonly Box[],
): string {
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
  return `words under ${name}, drawn in front of them at ${at}; the line of ${name} moved above this one draws it behind them, and ${narrow}moving ${name} ${move.side} ${inch(move.by)} in clears it`;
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
    if (f === undefined || q.kind === "group" || q.rotation !== 0 || f.emptyPlaceholder) return [];
    if (!inked(q)) return [];
    const named = c.flags.some((g) => g.covers && within(at, g.front) && within(path, g.back));
    if (named) return [];
    const hits = lines.flatMap((line) => {
      const cut = intersect(line, f.box);
      return cut !== null && cut.w > TOUCH && cut.h > INTO * line.h && draws(c, q, f.box, cut)
        ? [cut]
        : [];
    });
    const anchor = c.anchorOf(q);
    const name = anchor === null ? "another piece" : `{${anchor}}`;
    return hits.length === 0 ? [] : [factOf(name, e.box, f.box, hits, lines)];
  });
}
