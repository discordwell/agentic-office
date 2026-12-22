// A place that lies on a block its layout draws in one of the theme's dark colours, as a starter's place for one large
// figure does. A card there would be a box in a box, so a piece that asks for no look of its own stands on the block with
// none, its words in the inks that read on that colour.
import type { PieceTone } from "@agentic-office/types";
import { layoutOf } from "../../../pml/index.ts";
import type { Placed } from "../../content-area.ts";
import type { DeckWork } from "../../work.ts";
import { drawnRgb, onDark, rgbOf } from "../paint.ts";
import { toneOf, type Tone } from "./looks.ts";

/** The tones whose cards are in a dark colour of the theme, which a block may have. */
const BLOCKS: readonly (readonly [PieceTone, string])[] = [
  ["dark", "tx2"],
  ["accent", "accent1"],
];

/** The look of a piece on the block under its place; null where the layout draws none there, or the slide is dark. */
export function blockTone(w: DeckWork, at: Placed): Tone | null {
  const { slide } = at.slide;
  if (onDark(w, slide)) return null;
  const { x, y, w: wide, h } = at.box;
  const under = (layoutOf(w.state.deck, slide)?.shapes ?? []).findLast(
    ({ box: b, placeholder }) => placeholder === null && b.x <= x && b.y <= y && b.x + b.w >= x + wide && b.y + b.h >= y + h,
  );
  if (under === undefined || typeof under.fill === "string") return null;
  const rgb = drawnRgb(w, slide, under.fill)?.toUpperCase();
  const [tone] = BLOCKS.find(([, ref]) => rgbOf(w, slide, { ref })?.toUpperCase() === rgb) ?? [];
  return tone === undefined ? null : { ...toneOf(w, slide, tone), line: "none", bare: true, sunk: true };
}
