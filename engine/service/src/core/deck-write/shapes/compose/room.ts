// The room over and under a block's place that no other piece's ink takes, within the slide's content area: where new
// pieces do not fit the box a line gives, or the part of their place left free, they take it before their words are
// set smaller.
import type { Box, Emu } from "@agentic-office/types";
import { fitSlide, intersect, isBackground, type PieceExtent } from "../../../fit/index.ts";
import { masterOf } from "../../../pml/index.ts";
import { CLEAR, underTitle, type Placed } from "../../content-area.ts";
import type { DeckWork } from "../../work.ts";

/** Less room than this, in EMU, is no line of words: 0.1 in. */
const NONE = 91_440;

/** The place made as high as the content area leaves it room; null where that is no more than it has. */
export function higher(w: DeckWork, at: Placed): Placed | null {
  const { deck } = w.state;
  const body = masterOf(deck, at.slide.slide)?.placeholders.find((p) => p.type === "body")?.box;
  if (body == null) return null;
  const area = underTitle(w, at.slide, body);
  const b = at.box;
  const taken = at.placeholder?.path.join(",");
  const others = fitSlide(deck, at.slide.slide, w.ctx.fonts).pieces.filter(
    (p) => p.path.join(",") !== taken && !isBackground(p, deck.size),
  );
  const strip = { ...b, y: 0 as Emu, h: deck.size.cy };
  // A title's words, and any other piece's whole box, as the fill of a line under the content is its layout's; the words
  // alone of a piece whose box the place is a part of.
  const taking = (e: PieceExtent): Box | null =>
    at.slide.slide.pieces[e.path[0] ?? -1]?.placeholder?.type === "title" || intersect(e.box, b) !== null ? e.ink : e.box;
  const inks = others.flatMap((e) => taking(e) ?? []).filter((i) => intersect(i, strip) !== null && intersect(i, b) === null);
  const over = inks.filter((i) => i.y < b.y).map((i) => i.y + i.h + CLEAR);
  const under = inks.filter((i) => i.y > b.y).map((i) => i.y - CLEAR);
  const y = Math.min(b.y, Math.max(area.y, ...over));
  const foot = Math.max(b.y + b.h, Math.min(area.y + area.h, ...under));
  if (foot - y - b.h < NONE) return null;
  return { ...at, box: { ...b, y: y as Emu, h: (foot - y) as Emu } };
}
