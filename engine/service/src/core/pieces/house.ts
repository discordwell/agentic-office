// The deck's own boxes: pieces added to a deck that already draws its cards in one theme fill take the tone that draws
// that fill, so a new slide looks like its deck, and their words' floor is the least size those cards' words take,
// so new cards may be as small as the deck's own. Composed groups this engine wrote do not count, so a deck it made
// keeps the default tint and the 14 pt floor.
import type { PieceTone } from "@agentic-office/types";
import { effectiveRun, type DeckModel, type PieceModel, type SlideModel } from "../pml/index.ts";
import { COMPOSED, LEAST_PT, SMALLEST_BODY_PT } from "./dense.ts";
import { hasText } from "./members.ts";

/** The tone that draws each theme fill, as looks.ts's FILLS does on a light slide. */
const TONES: Readonly<Partial<Record<string, PieceTone>>> = {
  bg2: "tint",
  lt2: "tint",
  tx2: "dark",
  dk2: "dark",
  accent1: "accent",
  bg1: "plain",
  lt1: "plain",
};

const toneOf = (p: PieceModel): PieceTone | null => {
  if (p.kind !== "shape" || p.placeholder !== null || p.hidden) return null;
  if (p.geometry !== "roundRect" && p.geometry !== "rect") return null;
  if (!(p.text?.paragraphs.some(hasText) ?? false)) return null;
  const f = p.fill;
  if (typeof f !== "object" || !("slot" in f) || f.mods.length > 0) return null;
  return TONES[f.slot] ?? null;
};

interface Own {
  readonly tone: PieceTone;
  readonly slide: SlideModel;
  readonly path: readonly number[];
  readonly piece: PieceModel;
}

/** The deck's own text boxes with a theme fill, inside groups too but not in a composed one. */
function ownBoxes(deck: DeckModel): Own[] {
  const out: Own[] = [];
  const visit = (slide: SlideModel, pieces: readonly PieceModel[], at: readonly number[]): void =>
    pieces.forEach((p, i) => {
      if (p.kind === "group" && !COMPOSED.has(p.name)) visit(slide, p.children, [...at, i]);
      const tone = toneOf(p);
      if (tone !== null) out.push({ tone, slide, path: [...at, i], piece: p });
    });
  for (const s of deck.slides) visit(s, s.pieces, []);
  return out;
}

/** The tone of most of the deck's own text boxes with a theme fill, two or more of them; null for none. */
export function houseTone(deck: DeckModel): PieceTone | null {
  const counts = new Map<PieceTone, number>();
  for (const b of ownBoxes(deck)) counts.set(b.tone, (counts.get(b.tone) ?? 0) + 1);
  const [best] = [...counts].sort((a, b) => b[1] - a[1]);
  return best !== undefined && best[1] >= 2 ? best[0] : null;
}

const floors = new WeakMap<DeckModel, number>();
/** The height of a slide on which SMALLEST_BODY_PT reads from the back of a room, 7.5 in. */
const FULL_HEIGHT = 6_858_000;

/** A size on a slide 7.5 in high on this deck's slides: on one less high as much less, as it is shown as large. */
const onSlide = (deck: DeckModel, pt: number): number =>
  Math.round(pt * Math.min(1, deck.size.cy / FULL_HEIGHT) * 2) / 2;

/**
 * The size new cards' words take at the least where their place has room, in points: the smallest the deck's own cards
 * (houseTone's) set their words at, or, on a deck with no cards of its own, SMALLEST_BODY_PT.
 */
export function houseFloor(deck: DeckModel): number {
  const known = floors.get(deck);
  if (known !== undefined) return known;
  const tone = houseTone(deck);
  const sizes = ownBoxes(deck)
    .filter((b) => b.tone === tone)
    .flatMap((b) =>
      (b.piece.text?.paragraphs ?? []).flatMap((para, i) =>
        para.runs.flatMap((r, j) =>
          r.kind === "text" && r.text.trim() !== ""
            ? [effectiveRun(deck, b.slide, { piece: b.path }, i, j).sizePt]
            : [],
        ),
      ),
    );
  const floor = tone === null || sizes.length === 0 ? onSlide(deck, SMALLEST_BODY_PT) : Math.min(...sizes);
  floors.set(deck, floor);
  return floor;
}

/**
 * The size under which new cards' words are not written, in points: LEAST_PT, or the size of the deck's own cards'
 * words where that is smaller. No card added to the deck since raises it, so two saves of one slide name one size.
 */
export const leastSize = (deck: DeckModel): number => Math.min(onSlide(deck, LEAST_PT), houseFloor(deck));
