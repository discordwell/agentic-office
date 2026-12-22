// What a new card drawn as the deck's own has besides its parts: a badge, a pill on its top edge, and a frame round the
// cards that take a tone where others take none. Both are in the deck's second colour, or in the next of its colours
// that stands apart from the card's fill and the slide's ground.
import type { AddShapes, Box } from "@agentic-office/types";
import { IN, right } from "../../forms/seen.ts";
import { badgeAt, badgeH, badgeW } from "../shapes/compose/decor.ts";
import { bodyFace, lineWidth } from "../shapes/compose/widths.ts";
import { backgroundOf, distance, drawnRgb, rgbOf, textOn, type Paint } from "../shapes/paint.ts";
import type { Item } from "../shapes/told.ts";
import { fillXml, type Px } from "../shapes/xml.ts";
import type { Card, Ctx } from "./taken.ts";

/** The place among a card's parts of the one that draws its box; -1 for a card with none. */
export const boxIn = ({ leaves, box }: Card): number => leaves.findIndex((l) => l.filled && !l.round && l.box.w >= box.w * 0.6 && l.box.h >= box.h * 0.6);

/** The cards that stand out by their tone: those of a dark or accent one, where others have none such. */
export function toned(op: AddShapes): ReadonlySet<number> {
  const out = new Set(op.shapes.flatMap((s, i) => (s.slots?.tone === "accent" || s.slots?.tone === "dark" ? [i] : [])));
  return out.size === op.shapes.length ? new Set() : out;
}

/** Two colours a reader tells apart at a glance: 60 of 255 in one channel, or as much spread over the three. */
const apart = (a: string, b: string | null): boolean => b === null || distance(a, b) >= 60 ** 2;

/** The colour a mark on the card is drawn in. */
function markFill(c: Ctx, card: Card): Paint {
  const slide = c.at.slide.slide;
  const fill = card.leaves[boxIn(card)]?.fill;
  const under = [backgroundOf(c.w, slide), typeof fill === "object" ? drawnRgb(c.w, slide, fill) : null];
  const ref = ["accent2", "accent1", "accent3"].find((r) => {
    const rgb = rgbOf(c.w, slide, { ref: r });
    return rgb !== null && under.every((u) => apart(rgb, u));
  });
  return { ref: ref ?? "tx1" };
}

/** The outline of a card that stands out by its tone. */
export const frameLine = (c: Ctx, card: Card): string => `<a:ln w="28575">${fillXml("a:", markFill(c, card))}</a:ln>`;

/** The badge of the `i`th card, whose box is `box`: its pill and its words; null where they are wider than the card. */
export function badgeOn(c: Ctx, x: Px, i: number, card: Card, box: Box, stacked: boolean): Item[] | null {
  const words = c.op.shapes[i]?.slots?.badge ?? null;
  if (words === null) return [];
  const { slide } = c.at.slide;
  const k = Math.min(1, c.w.state.deck.size.cy / (7.5 * IN));
  const badgeWidth = lineWidth(x.face ?? bodyFace(c.w, slide), words.text, { bold: true, pt: 100, caps: true });
  const [w, most] = [badgeW(badgeWidth, k), box.w - 0.2 * IN];
  if (w > most) return null;
  const badgeFill = markFill(c, card);
  const id = (): number => c.w.shapeIds.next(slide.part, c.w.plan.tokens(slide.part));
  // Cards one under the other are as wide as the slide: a badge stands at their end, clear of their words.
  const cx = stacked ? right(box) - 0.15 * IN - w / 2 : box.x + box.w / 2;
  return badgeAt({ x, id, badgeFill, badgeInk: textOn(c.w, slide, badgeFill), badgeWidth }, { badge: words }, { k }, { cx, y: box.y - badgeH(k) / 2, most });
}
