// Pieces of a slide that stand on one another as they were meant to, which a layout's faults name and nobody would
// mind: words whole on a card or a panel, with none of its own words under them; words whose line only, and none of
// their letters, reaches into what is beside them; and pieces of a slide that works by clicks, which are not all seen at
// once. A fault is told where letters meet letters, where a filled piece hides letters, and where some of a piece's
// words stand on a card and some do not, or run over its edge.
import type { Box } from "@agentic-office/types";
import { intersect } from "@agentic-office/service/core/fit";
import type { DrawnDeck } from "../deck/drawn.ts";
import type { Standing } from "../deck/faults.ts";
import { inkOf, wordsIn } from "../deck/onto-nothing.ts";
import { drawingsBehind } from "../deck/over.ts";
import { leaves, type Piece, type Slide } from "./drawn-slide.ts";

/** Letters that meet by less than this, 0.03 in, are not seen to. */
const TOUCH = 27_432;
/** Words this much past a card's edge, 0.05 in, are still on it: a face's widths are known no closer. */
const EDGE = 45_720;

const letters = ({ model, extent }: Piece): Box[] => extent.words.map((line) => inkOf(line, wordsIn(model)));
const meet = (a: Box, b: Box): boolean => {
  const i = intersect(a, b);
  return i !== null && i.w > TOUCH && i.h > TOUCH;
};
const inside = (a: Box, b: Box): boolean =>
  a.x >= b.x - EDGE && a.y >= b.y - EDGE && a.x + a.w <= b.x + b.w + EDGE && a.y + a.h <= b.y + b.h + EDGE;

/** Whether some of the lines reach onto the box, and not all of them stand on it whole. */
const crosses = (lines: readonly Box[], box: Box): boolean =>
  lines.some((l) => meet(l, box)) && !lines.every((l) => inside(l, box));

/** What a viewer sees the edge of: a filled piece's box, or one with an outline. */
const edgeOf = ({ model, extent }: Piece): Box | null => (extent.opaque || model.outline ? extent.box : null);

/** Whether a viewer sees a fault where the two meet; null where only what they draw could say, as for a turned piece. */
function seen(front: Piece, back: Piece): boolean | null {
  const [f, b] = [front.extent, back.extent];
  if (f.content || b.content || f.turned || b.turned || f.drawn() !== null || b.drawn() !== null) return null;
  const [over, under] = [letters(front), letters(back)];
  if (over.some((l) => under.some((u) => meet(l, u)))) return true;
  if (f.opaque && under.some((u) => meet(u, f.box))) return true;
  const [card, frame] = [edgeOf(back), edgeOf(front)];
  return (card !== null && crosses(over, card)) || (frame !== null && crosses(under, frame));
}

const FRONT = /^(?:⚑ )?in front of .*?\{([a-z0-9]+)\}/u;
const UNDER = /^(?:⚑ )?words under \{([a-z0-9]+)\}/u;
const BAND = /past the foot of the band they are drawn on, \{([a-z0-9]+)\}/u;
const OVER = /^(?:⚑ )?words over (the (?:layout|master)'s \w+)/u;

/** A fault of one piece with another. */
const MEETS = /^(?:⚑ )?(?:in front of|words under|words over) |past the foot of the band/u;

/** Whether two pieces that a fault names stand so on purpose. */
function pairMeant(s: Slide, front: string, back: string): boolean {
  const [f, b] = [s.at.get(front), s.at.get(back)];
  if (f === undefined || b === undefined) return false;
  return leaves(s.fit, f).every((x) => leaves(s.fit, b).every((y) => seen(x, y) === false));
}

/** Whether a piece's words stand clear of each such drawing of the layout or the master, or whole on it. */
function panelMeant(d: DrawnDeck, s: Slide, own: string, what: string): boolean {
  const path = s.at.get(own);
  if (path === undefined) return false;
  const lines = leaves(s.fit, path).flatMap(letters);
  return lines.length > 0 && drawingsBehind(d.deck, s.fit.slide, d.ink).every((x) => x.what !== what || !crosses(lines, x.box));
}

/** Whether a fault of the laid-out deck is one that its slide was meant to show. */
export function meantIn(d: DrawnDeck, slideAt: (anchor: string) => Slide | null): (f: Standing) => boolean {
  return (f) => {
    const s = slideAt(f.anchor);
    if (s?.clicks === true && MEETS.test(f.text)) return true;
    const own = f.key.split(">")[0] ?? "";
    if (s === null) return false;
    const [on, by, band, what] = [FRONT, UNDER, BAND, OVER].map((r) => r.exec(f.text)?.[1]);
    if (on !== undefined) return pairMeant(s, own, on);
    if (by !== undefined) return pairMeant(s, by, own);
    if (band !== undefined) return pairMeant(s, own, band);
    return what !== undefined && panelMeant(d, s, own, what);
  };
}
