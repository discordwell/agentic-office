// A slide this session's removals left mostly empty: it holds fewer words than when the session opened the deck, and
// the ink in its content area (bands.ts's measure), a third of the area's height or more then, is under a third now. A
// look names it and asks for content, so a slide cut down to a line or two is not left so.
import type { PieceModel, TextBody } from "@agentic-office/service/core/pml";
import { readDeck, type DeckModel } from "@agentic-office/service/core/pml";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { inkShare } from "@agentic-office/deck/bands";
import { slideFit } from "@agentic-office/deck/drawn";

/** A slide's content area under this share of ink is mostly empty. */
const FULL = 1 / 3;

export function deckOf(bytes: Uint8Array): DeckModel | null {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) return null;
  const deck = readDeck(opened.doc);
  return deck.ok ? deck.model : null;
}

const bodyLength = (t: TextBody | null): number =>
  (t?.paragraphs ?? []).reduce(
    (n, p) => n + p.runs.reduce((m, r) => m + (r.kind === "text" ? r.text.trim().length : 0), 0),
    0,
  );

/** The length of the words a slide's pieces hold, their cells' and members' too. */
const wordsIn = (pieces: readonly PieceModel[]): number =>
  pieces.reduce(
    (n, p) =>
      n +
      bodyLength(p.text) +
      (p.table?.rows ?? []).reduce(
        (m, r) => m + r.cells.reduce((k, c) => k + bodyLength(c.text), 0),
        0,
      ) +
      wordsIn(p.children),
    0,
  );

const shareOf = (deck: DeckModel, i: number): number | null => {
  const sf = slideFit(deck, i);
  return sf === null ? null : inkShare(deck, sf);
};

/** Each slide of `now` this session emptied, by its index, with its ink's share now and in `opened`, the deck opened. */
export function emptiedSlides(
  opened: Uint8Array,
  now: Uint8Array,
): { readonly index: number; readonly share: number; readonly was: number }[] {
  const [before, after] = [deckOf(opened), deckOf(now)];
  if (before === null || after === null) return [];
  return after.slides.flatMap((s, index) => {
    const k = before.slides.findIndex((b) => b.key === s.key);
    const old = before.slides[k];
    if (old === undefined || wordsIn(s.pieces) >= wordsIn(old.pieces)) return [];
    const [share, was] = [shareOf(after, index), shareOf(before, k)];
    if (share === null || was === null || share >= FULL || was < FULL) return [];
    return [{ index, share, was }];
  });
}

const pct = (share: number): number => Math.round(share * 100);

/** The look's note on a slide this session emptied: what is left of it, and what to do. */
export const emptiedNote = (
  e: { readonly share: number; readonly was: number },
  n: number,
): string =>
  `slide ${n}: this session's removals left its content area ${pct(e.share)}% full (${pct(e.was)}% when the deck was opened): fill it from the request, or ask the user what goes there, unless the request asks for less on it`;
