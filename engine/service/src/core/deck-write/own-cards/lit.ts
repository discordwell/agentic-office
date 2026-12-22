// The two looks a deck may give one card on one slide: lit, the one under discussion, and dimmed, those beside it. New
// cards are lit, but where a tone sets some of them apart: then those are lit and the others dimmed.
import { contrast } from "../../checks/sheet-look.ts";
import { holds } from "../../forms/seen.ts";
import { backgroundOf, drawnRgb, rgbOf } from "../shapes/paint.ts";
import type { Card, Ctx } from "./taken.ts";

/** The least contrast at which large words read (WCAG 2): a card is dimmed with less, and lit with it or more. */
const READS = 3;

/** How well the words of a card read where they do so least: their contrast with what is behind them. */
function strength(c: Ctx, card: Card): number {
  const { slide } = c.at.slide;
  const shown = (fill: Card["leaves"][number]["fill"]): string | null => (typeof fill === "object" ? drawnRgb(c.w, slide, fill) : null);
  const ground = backgroundOf(c.w, slide) ?? rgbOf(c.w, slide, { ref: "bg1" });
  const each = card.leaves.flatMap((l, k) => {
    if (!l.words) return [];
    const ink = l.ink === null ? rgbOf(c.w, slide, { ref: "tx1" }) : drawnRgb(c.w, slide, l.ink);
    const under = card.leaves.slice(0, k + 1).filter((o) => o.filled && (o === l || holds(o.box, l.box))).at(-1);
    const on = (under === undefined ? null : shown(under.fill)) ?? ground;
    return ink === null || on === null ? [] : [contrast(ink, on)];
  });
  return Math.min(...each);
}

export interface Looks {
  readonly lit: Card;
  readonly dim: Card;
}

/** The lit and the dimmed look of cards that stood on one slide; null where all of them read, or none does. */
export function looksOf(c: Ctx, cards: readonly Card[]): Looks | null {
  const each = cards.map((card) => ({ card, by: strength(c, card) })).filter((x) => Number.isFinite(x.by)).sort((a, b) => b.by - a.by);
  const [lit, dim] = [each[0], each.at(-1)];
  return lit === undefined || dim === undefined || lit.by < READS || dim.by >= READS ? null : { lit: lit.card, dim: dim.card };
}
