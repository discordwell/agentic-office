// What the slides that draw a master's piece draw over it, where a slide or a layout holds the same picture of its own,
// so two draw at once, and whose words run into a small picture there, with the place that is free for it: read from the deck's model and each slide's fit.
import type { OpenDocument } from "@agentic-office/contracts";
import type { Box } from "@agentic-office/types";
import { partBytes } from "@agentic-office/service/core";
import type { MasterPiece } from "@agentic-office/service/core/pieces";
import {
  layoutOf,
  type DeckModel,
  type MasterModel,
  type PieceModel,
  type SlideModel,
} from "@agentic-office/service/core/pml";
import type { InchBox } from "@agentic-office/service/ao/deck";
import type { SlideFit } from "./drawn.ts";
import { EMU, inches, layoutsShown, offered, placesShown, type Offered } from "./master-room.ts";
import { inked, inOwnPlace, meets } from "./over.ts";

/** One thing on a slide that meets a master's piece. */
export interface Met {
  readonly slide: number;
  /** The slide's own piece; null for one its layout draws. */
  readonly anchor: string | null;
  readonly layout: string;
  readonly what: string;
}

/** Words a slide draws over it; `placed`, in a place its layout puts there, so the slide's own file names nothing. */
export interface Words {
  readonly slide: number;
  readonly anchor: string | null;
  readonly placed: boolean;
}

/** A layout's place it stands in. */
export interface Stands {
  readonly layout: string;
  readonly place: string;
}

export interface Seen {
  /** What lies in front of it: a slide's own picture, table, chart or filled shape, or its layout's. */
  readonly over: readonly Met[];
  /** The same picture held by a slide, or its layout, of its own. */
  readonly copies: readonly Met[];
  /** Of a small picture alone, as is all that follows: words that run into it. */
  readonly words: readonly Words[];
  readonly stands: readonly Stands[];
  /** The slide's edge it runs farthest past, and by how many inches; null for none. */
  readonly past: { readonly side: string; readonly by: number } | null;
  /** Where one of its size is clear, when it meets words, a place or an edge; null where no corner has room. */
  readonly free: Offered | null;
}

export interface SeenCtx {
  readonly fits: readonly (SlideFit | null)[];
  readonly anchorOf: (p: PieceModel) => string | null;
  readonly doc: OpenDocument;
}

/** Whether the slide draws its master's own pieces. */
export const drawsMaster = (m: MasterModel, s: SlideModel): boolean =>
  s.showMasterShapes && m.layouts.find((l) => l.part === s.layout)?.showMasterShapes !== false;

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

/**
 * A picture of more of the slide than this is a band or a background, over which words stand by design; so is one that
 * reaches from side to side of it, or from top to bottom, however thin.
 */
const SMALL = 0.125;
const ACROSS = 0.9;
const isSmall = (deck: DeckModel, p: PieceModel): boolean =>
  p.kind === "picture" &&
  p.box.w * p.box.h <= SMALL * deck.size.cx * deck.size.cy &&
  p.box.w < ACROSS * deck.size.cx &&
  p.box.h < ACROSS * deck.size.cy;

function pastEdge(deck: DeckModel, b: InchBox): Seen["past"] {
  const [w, h] = [deck.size.cx / EMU, deck.size.cy / EMU];
  const sides = [
    { side: "left", by: -b.x },
    { side: "top", by: -b.y },
    { side: "right", by: b.x + b.w - w },
    { side: "bottom", by: b.y + b.h - h },
  ].sort((p, q) => q.by - p.by);
  const most = sides[0];
  return most === undefined || most.by < 0.05 ? null : most;
}

interface Drawn {
  readonly met: Met;
  readonly p: PieceModel;
  readonly box: Box;
  readonly solid: boolean;
}

/** Everything a slide and its layout draw in front of the master's pieces. */
function drawnOn(c: SeenCtx, deck: DeckModel, on: OnSlide): Drawn[] {
  const layout = layoutOf(deck, on.slide);
  const met = (p: PieceModel, anchor: string | null): Met => ({
    slide: on.number,
    layout: layout?.name ?? "",
    anchor,
    what: whatOf(p),
  });
  return [
    ...on.fit.all.flatMap(([p, , e]) =>
      e === undefined || p.hidden || p.kind === "group"
        ? []
        : [{ met: met(p, c.anchorOf(p)), p, box: e.box, solid: e.content || e.opaque }],
    ),
    ...(layout?.shapes ?? []).flatMap((p) =>
      p.hidden ? [] : [{ met: met(p, null), p, box: p.box, solid: inked(p) }],
    ),
  ];
}

const wordsOn = (c: SeenCtx, deck: DeckModel, on: OnSlide, own: PieceModel): Words[] =>
  on.fit.all.flatMap(([p, , e]) =>
    e === undefined || p.hidden || !e.words.some((w) => meets(w, own.box))
      ? []
      : [{ slide: on.number, anchor: c.anchorOf(p), placed: inOwnPlace(deck, on.slide, p, own.box) }],
  );

/** What the slides that draw a master's piece hold with it; `own`: the piece on each master it stands for. */
export function seenOf(deck: DeckModel, c: SeenCtx, own: readonly MasterPiece[]): Seen {
  const each = own.map((x) => {
    const on = deck.slides.flatMap((slide, i): OnSlide[] => {
      const fit = c.fits[i] ?? null;
      return fit === null || slide.master !== x.master.part || !drawsMaster(x.master, slide)
        ? []
        : [{ slide, number: i + 1, fit }];
    });
    const drawn = on.flatMap((o) => drawnOn(c, deck, o));
    const copies = drawn.filter((d) => sameImage(c, d.p, x.piece));
    const over = drawn.filter((d) => d.solid && !copies.includes(d) && meets(d.box, x.piece.box));
    const small = isSmall(deck, x.piece);
    const stands = layoutsShown(deck, x.master).flatMap((shown) =>
      placesShown(deck, x.master, shown)
        .filter((p) => meets(p.box, x.piece.box))
        .map((p) => ({ layout: shown.layout.name, place: p.name })),
    );
    return {
      copies,
      over,
      words: small ? on.flatMap((o) => wordsOn(c, deck, o, x.piece)) : [],
      stands: small ? stands : [],
    };
  });
  const [words, stands, copies] = [
    each.flatMap((e) => e.words),
    each.flatMap((e) => e.stands),
    each.flatMap((e) => e.copies),
  ];
  const piece = own[0]?.piece;
  const except = new Set([...own.map((x) => x.piece), ...copies.map((d) => d.p)]);
  const box = piece === undefined || !isSmall(deck, piece) ? null : inches(piece.box);
  const past = box === null ? null : pastEdge(deck, box);
  return {
    over: each.flatMap((e) => e.over.map((d) => d.met)),
    copies: copies.map((d) => d.met),
    words,
    stands,
    past,
    free:
      box === null || (past === null && words.length + stands.length === 0)
        ? null
        : offered(deck, own.map((x) => x.master), c.fits, box, except),
  };
}
