// A slide's own picture on a small one that its layout or master draws, as a logo a script sets on every slide where the
// pattern has a funder's mark, or the same logo already: both show, one through or cut by the other. Told by what the two
// draw, not by their frames. Silent where the slide's picture hides the other whole or a piece covers it, where the other
// fills its frame, as a ground that pictures stand on does, and where either cannot be read.
import type { DeckRead, Finding } from "@agentic-office/service/ao/check";
import type { PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import type { Box } from "@agentic-office/types";
import { shareOf } from "@agentic-office/deck/behind";
import { slideFit, type SlideFit } from "@agentic-office/deck/drawn";
import { inksOf, pixelsIn } from "@agentic-office/deck/image-parts";
import { drawingsBehind } from "@agentic-office/deck/over";
import type { DeckLook } from "./parts.ts";
import { slidesOf, type Spot } from "@agentic-office/service/ao/found";

/** The most of the slide that a mark of the layout takes: a larger picture is part of its ground. */
const MARK = 0.05;
/** A picture is read in so many cells across and down, and one that draws in this share of them fills its frame. */
const CELLS = 24;
const FILLS = 0.9;
/** The share of the mark that lies under the slide's picture, and that still shows, from which on both are seen to meet. */
const MET = 0.15;
const LEFT = 0.1;
/** Of a cell, the share that is drawn at all: letters fill little of theirs. */
const INKED = 0.2;
/** A colour whose every part is this light is a scan's or a photo's white paper. */
const PAPER = 0xf0;
/** Places nearer than this, 0.1 in, are one. */
const NEAR = 91_440;

/** What a picture draws in a part of the slide: its colour's own white too, where it lets the slide show elsewhere. */
type Draws = (area: Box) => { readonly inked: boolean; readonly covers: boolean };
type Pixels = ReturnType<typeof pixelsIn>;

const cellsOf = (b: Box): Box[] =>
  Array.from({ length: CELLS * CELLS }, (_, i) => ({ x: b.x + ((i % CELLS) * b.w) / CELLS, y: b.y + (Math.floor(i / CELLS) * b.h) / CELLS, w: b.w / CELLS, h: b.h / CELLS }) as Box);
const isPaper = (rgb: string): boolean => [0, 2, 4].every((i) => Number.parseInt(rgb.slice(i, i + 2), 16) >= PAPER);
const isNear = (a: Box, b: Box): boolean => (["x", "y", "w", "h"] as const).every((k) => Math.abs(a[k] - b[k]) < NEAR);
const holds = (a: Box, b: Box): boolean => b.x >= a.x && b.y >= a.y && b.x + b.w <= a.x + a.w && b.y + b.h <= a.y + a.h;

/** What a picture that stands upright in `frame` draws; null where it cannot be read. */
function drawsOf(p: PieceModel, frame: Box, pixels: Pixels): Draws | null {
  const media = p.picture?.media ?? null;
  const mean = media === null || p.rotation !== 0 ? null : pixels(media);
  if (mean === null) return null;
  const clear = (mean({ x0: 0, y0: 0, x1: 1, y1: 1 })?.cover ?? 0) < 1;
  return (area) => {
    const middle = { x: area.x + area.w / 2, y: area.y + area.h / 2 };
    const inside = middle.x >= frame.x && middle.x <= frame.x + frame.w && middle.y >= frame.y && middle.y <= frame.y + frame.h;
    const m = inside ? mean(shareOf(area, frame, p)) : null;
    return { inked: m !== null && m.cover > INKED && (clear || !isPaper(m.rgb)), covers: m !== null && m.cover > 0.5 };
  };
}

/** Whether both are seen, one on the other. */
function isMet(mark: Draws, frame: Box, own: Draws): boolean {
  const cells = cellsOf(frame);
  const inked = cells.filter((c) => mark(c).inked);
  const met = inked.filter((c) => own(c).covers).length;
  return inked.length > 0 && inked.length < FILLS * cells.length && met >= MET * inked.length && inked.length - met >= LEFT * inked.length;
}

interface Met extends Spot {
  readonly whose: string;
  readonly own: Box;
  readonly mark: Box;
}

const picturesOf = ({ all }: SlideFit): { readonly p: PieceModel; readonly box: Box }[] => all.flatMap(([p, , e]) => (p.kind === "picture" && !p.hidden && e !== undefined ? [{ p, box: e.box }] : []));
/** Whether a filled piece of the slide, which is no picture, hides the place. */
const isCovered = ({ all }: SlideFit, place: Box): boolean => all.some(([p, , e]) => p.kind !== "group" && e?.opaque === true && !e.content && holds(e.box, place));

function metOn({ deck }: DeckRead, s: SlideModel, i: number, pixels: Pixels, ink: ReturnType<typeof inksOf>): Met[] {
  const most = MARK * deck.size.cx * deck.size.cy;
  const marks = drawingsBehind(deck, s, ink).filter(({ piece: { kind, box } }) => kind === "picture" && box.w * box.h <= most);
  const sf = marks.length === 0 || s.hidden ? null : slideFit(deck, i);
  if (sf === null) return [];
  return picturesOf(sf).flatMap(({ p, box }) =>
    marks.flatMap(({ piece, what }): Met[] => {
      const [mark, own] = [drawsOf(piece, piece.box, pixels), drawsOf(p, box, pixels)];
      if (mark === null || own === null || isCovered(sf, piece.box) || !isMet(mark, piece.box, own)) return [];
      return [{ key: `picture on ${what}`, slide: i + 1, whose: what.replace("'s picture", ""), own: box, mark: piece.box }];
    }),
  );
}

function metIn(read: DeckRead): Met[] {
  const [pixels, ink] = [pixelsIn(read.doc), inksOf(read.doc)];
  return read.deck.slides.flatMap((s, i) => metOn(read, s, i, pixels, ink));
}

export function picturesMet({ was, now }: DeckLook): Finding[] {
  const all = metIn(now);
  const had = was === null || all.length === 0 ? [] : metIn(was);
  const met = all.filter((x) => !had.some((o) => isNear(o.own, x.own) && isNear(o.mark, x.mark)));
  const [first] = met;
  if (first === undefined) return [];
  return [
    {
      ...{ key: first.key, at: slidesOf(met), rank: 2 },
      seen: `a picture of the slide lies on one that ${first.whose} draws there, and both show`,
      fix: `Move the slide's own clear of it, or take it off where ${first.whose} has that mark already`,
    },
  ];
}
