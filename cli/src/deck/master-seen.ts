// What the slides that draw a master's piece draw over it, and where a slide or a layout holds the same picture of its
// own, so two draw at once: read from the deck's model and each slide's fit.
import type { OpenDocument } from "@agentic-office/contracts";
import type { Box } from "@agentic-office/types";
import { partBytes } from "@agentic-office/service/core";
import { masterPieces, type MasterPiece } from "@agentic-office/service/core/pieces";
import {
  layoutOf,
  type DeckModel,
  type MasterModel,
  type PieceModel,
  type SlideModel,
} from "@agentic-office/service/core/pml";
import type { SlideFit } from "./drawn.ts";
import { inked } from "./over.ts";

/** One thing on a slide that meets a master's piece. */
export interface Met {
  readonly slide: number;
  /** The slide's own piece; null for one its layout draws. */
  readonly anchor: string | null;
  readonly layout: string;
  readonly what: string;
}

export interface Seen {
  /** What lies in front of it: a slide's own picture, table, chart or filled shape, or its layout's. */
  readonly over: readonly Met[];
  /** The same picture held by a slide, or its layout, of its own. */
  readonly copies: readonly Met[];
}

export interface SeenCtx {
  readonly fits: readonly (SlideFit | null)[];
  readonly anchorOf: (p: PieceModel) => string | null;
  readonly doc: OpenDocument;
}

/** Whether the slide draws its master's own pieces. */
export const drawsMaster = (m: MasterModel, s: SlideModel): boolean =>
  s.showMasterShapes && m.layouts.find((l) => l.part === s.layout)?.showMasterShapes !== false;

/** The engine's own overlap threshold on each axis, 0.05 in (over.ts). */
const MIN = 45_720;
export const meets = (a: Box, b: Box): boolean =>
  Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x) > MIN &&
  Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y) > MIN;

function sameImage(c: SeenCtx, a: PieceModel, b: PieceModel): boolean {
  const [x, y] = [a.picture?.media ?? null, b.picture?.media ?? null];
  if (x === null || y === null) return false;
  if (x === y) return true;
  const [p, q] = [partBytes(c.doc, x), partBytes(c.doc, y)];
  return p?.ok === true && q?.ok === true && Buffer.compare(p.bytes, q.bytes) === 0;
}

const WHAT: Readonly<Partial<Record<PieceModel["kind"], string>>> = { text: "text box", shape: "shape" };
const whatOf = (p: PieceModel): string => WHAT[p.kind] ?? p.kind;

interface OnSlide {
  readonly slide: SlideModel;
  readonly number: number;
  readonly fit: SlideFit;
}

function metOn(c: SeenCtx, deck: DeckModel, on: OnSlide, own: PieceModel): Seen {
  const layout = layoutOf(deck, on.slide);
  const at = { slide: on.number, layout: layout?.name ?? "" };
  const drawn = [
    ...on.fit.all.flatMap(([p, , e]) =>
      e === undefined || p.hidden || p.kind === "group"
        ? []
        : [{ p, box: e.box, solid: e.content || e.opaque, anchor: c.anchorOf(p) }],
    ),
    ...(layout?.shapes ?? []).flatMap((p) =>
      p.hidden ? [] : [{ p, box: p.box, solid: inked(p), anchor: null }],
    ),
  ];
  const copies = drawn.filter((d) => sameImage(c, d.p, own));
  const over = drawn.filter((d) => d.solid && !copies.includes(d) && meets(d.box, own.box));
  const met = (d: (typeof drawn)[number]): Met => ({ ...at, anchor: d.anchor, what: whatOf(d.p) });
  return { over: over.map(met), copies: copies.map(met) };
}

/** By the anchor of each master's own piece, what the slides that draw it hold over it or of the same picture. */
export function masterSeen(deck: DeckModel, c: SeenCtx): Map<string, Seen> {
  const slides = (x: MasterPiece): OnSlide[] =>
    deck.slides.flatMap((slide, i) => {
      const fit = c.fits[i] ?? null;
      return fit === null || slide.master !== x.master.part || !drawsMaster(x.master, slide)
        ? []
        : [{ slide, number: i + 1, fit }];
    });
  return new Map(
    masterPieces(deck).map((x) => {
      const met = slides(x).map((on) => metOn(c, deck, on, x.piece));
      return [x.anchor, { over: met.flatMap((m) => m.over), copies: met.flatMap((m) => m.copies) }] as const;
    }),
  );
}
