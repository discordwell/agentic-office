// Which flags an arm prints, and how many: departures only in P-A with classes on, fit, overlap and off-slide flags
// only with geometry "flags". A count is of what the text prints, so where the value holds a slide the renderer counts
// its flags, and where it does not, it takes the value's own number.
import type {
  DeckFlag,
  DeckHeader,
  DeckProjection,
  DeckViewSwitches,
  PieceView,
  SlideView,
} from "../deck/projection.ts";

/** The deck's slides: each master's count, summed. */
export function slideCount(h: DeckHeader): number {
  return h.themes.reduce((n, t) => n + t.slides, 0);
}

export function shownFlags(flags: readonly DeckFlag[], arm: DeckViewSwitches): DeckFlag[] {
  return flags.filter((f) =>
    f.flag === "departs" ? arm.view === "p_a" && arm.classes : arm.geometry === "flags",
  );
}

function pieceFlags(p: PieceView, arm: DeckViewSwitches): number {
  return (
    shownFlags(p.flags, arm).length +
    p.units.reduce(
      (n, u) => n + u.paragraphs.reduce((m, x) => m + shownFlags(x.flags, arm).length, 0),
      0,
    ) +
    p.children.reduce((n, c) => n + pieceFlags(c, arm), 0)
  );
}

export function slideFlags(s: SlideView, arm: DeckViewSwitches): number {
  return (
    s.pieces.reduce((n, p) => n + pieceFlags(p, arm), 0) +
    s.notes.paragraphs.reduce((n, x) => n + shownFlags(x.flags, arm).length, 0)
  );
}

export interface FlagCounts {
  readonly total: number;
  readonly slides: readonly number[];
  readonly bySlide: ReadonlyMap<number, number>;
}

export function countFlags(p: DeckProjection, arm: DeckViewSwitches): FlagCounts {
  const bySlide = new Map(p.slides.map((s) => [s.number, slideFlags(s, arm)] as const));
  const whole = p.slides.length === slideCount(p.header);
  if (!whole) return { total: p.header.flagged.count, slides: p.header.flagged.slides, bySlide };
  const slides = [...bySlide].filter(([, n]) => n > 0).map(([k]) => k);
  return { total: [...bySlide.values()].reduce((a, b) => a + b, 0), slides, bySlide };
}
