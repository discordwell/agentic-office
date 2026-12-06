// Changes to a briefing that the families plant: a piece replaced, a piece added, a slide changed. Each returns a new
// deck; the briefing is never changed in place.
import type { GDeck, GPara, GPiece, GRun, GSlide } from "../model.ts";

export function withSlide(deck: GDeck, i: number, f: (s: GSlide) => GSlide): GDeck {
  return { ...deck, slides: deck.slides.map((s, n) => (n === i ? f(s) : s)) };
}

export function withPiece(deck: GDeck, i: number, name: string, f: (p: GPiece) => GPiece): GDeck {
  return withSlide(deck, i, (s) => ({
    ...s,
    pieces: s.pieces.map((p) => (p.name === name ? f(p) : p)),
  }));
}

export const addPieces = (deck: GDeck, i: number, pieces: readonly GPiece[]): GDeck =>
  withSlide(deck, i, (s) => ({ ...s, pieces: [...s.pieces, ...pieces] }));

/** Every run of a shape's paragraphs (all when `only` is absent) given `extra`. */
export function styleRuns(p: GPiece, extra: Partial<GRun>, only?: number): GPiece {
  if (p.kind !== "shape" || p.body === undefined) return p;
  const paras = p.body.paras.map((q, n): GPara =>
    only === undefined || only === n ? { ...q, runs: q.runs.map((r) => ({ ...r, ...extra })) } : q,
  );
  return { ...p, body: { ...p.body, paras } };
}

/** Slide indexes whose layout is one of `layouts` and that hold a piece named `piece`, from slide 2. */
export function slidesWith(deck: GDeck, layouts: readonly string[], piece: string): number[] {
  return deck.slides.flatMap((s, i) =>
    i > 0 && layouts.includes(s.layout) && s.pieces.some((p) => p.name === piece) ? [i] : [],
  );
}

export const pieceOn = (deck: GDeck, i: number, name: string): GPiece | undefined =>
  deck.slides[i]?.pieces.find((p) => p.name === name);
