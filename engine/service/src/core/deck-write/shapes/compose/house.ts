// The deck's own boxes: pieces added to a deck that already draws its cards in one theme fill take the tone that draws
// that fill, so a new slide looks like its deck. Composed groups this engine wrote do not count, so a deck it made
// keeps the default tint.
import type { PieceTone } from "@agentic-office/types";
import { COMPOSED } from "../../../pieces/dense.ts";
import { hasText } from "../../../pieces/members.ts";
import type { DeckModel, PieceModel } from "../../../pml/index.ts";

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

/** The tone of most of the deck's own text boxes with a theme fill, two or more of them; null for none. */
export function houseTone(deck: DeckModel): PieceTone | null {
  const counts = new Map<PieceTone, number>();
  const visit = (pieces: readonly PieceModel[]): void => {
    for (const p of pieces) {
      if (p.kind === "group" && !COMPOSED.has(p.name)) visit(p.children);
      const t = toneOf(p);
      if (t !== null) counts.set(t, (counts.get(t) ?? 0) + 1);
    }
  };
  for (const s of deck.slides) visit(s.pieces);
  const [best] = [...counts].sort((a, b) => b[1] - a[1]);
  return best !== undefined && best[1] >= 2 ? best[0] : null;
}
