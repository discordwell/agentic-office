// Captions by place (the line set right above a row of boxes, an option word's question and a blank's next line),
// for labels.ts, own-words.ts and the claim of form-places.ts. Hung right under a box, a caption names that box; a
// line that hangs under a rule, with the rest of its text line under one widget, or in a row of captions each under
// a box of its own, is that one's caption, not the label of the box below it. Such a row set close under one row of
// boxes and over the next reads either way, so the order in labels.ts decides.
import type { Rect } from "@agentic-office/types";
import type { Piece } from "./page-text.ts";
import { ITEM, itemBefore, SAME_EDGE } from "./place-lines.ts";
import {
  ABOVE_LINES,
  found,
  HANG_GAP_EM,
  hangs,
  height,
  LINE,
  onBand,
  overlapsX,
  type Found,
  type PagePlaces,
  type PlaceWidget,
} from "./place.ts";

export const BELOW_LINES = 1.5;
/** An option word's question stands within this many line heights over it. */
export const QUESTION_LINES = 4;

/**
 * The rule or widget a piece hangs under, when the piece is that line's caption below it: a rule a hand signs, with
 * room above it to write in, clear of words, widgets and boxes ("Signature" under its rule); or a widget under which
 * a second caption of the same text line hangs, as one line's parts are named ("Number Street Suite"), or under which
 * it hangs as every caption on its band hangs under a box of its own. A caption at the top of a ruled cell hangs
 * under the cell's top edge too, but the cell above fills that room.
 */
export function captionOf(places: PagePlaces, p: Piece): Rect | null {
  const room = (b: Rect): Rect => ({
    ...b,
    top: b.top - ABOVE_LINES * LINE * p.size,
    bottom: b.top - 1,
  });
  const meets = (r: Rect, o: Rect): boolean =>
    overlapsX(o, r) && Math.min(o.bottom, r.bottom) > Math.max(o.top, r.top);
  const clear = (b: Rect): boolean =>
    !places.pieces.some((q) => meets(room(b), q.rect)) &&
    !places.widgets.some((o) => meets(room(b), o.rect)) &&
    !places.boxes.some((o) => o !== b && o.x1 - o.x0 > 2 && meets(room(b), o));
  const rule = places.boxes.find((b) => height(b) <= 2 && hangs(b, p) && clear(b));
  if (rule !== undefined) return rule;
  const hungUnder = (q: Piece): PlaceWidget | undefined =>
    places.widgets.find((o) => hangs(o.rect, q));
  const under = hungUnder(p);
  if (under === undefined) return null;
  const named = places.pieces.some((q) => q !== p && q.line === p.line && hangs(under.rect, q));
  // A row of captions on one band in one size, each hung under its own box of the row above: "City", "State", "ZIP
  // code".
  const band = places.pieces.filter(
    (q) => onBand(q.rect, p.rect) && Math.abs(q.size - p.size) <= 0.6,
  );
  const boxes = band.map(hungUnder);
  const row = band.length >= 2 && !boxes.includes(undefined) && new Set(boxes).size === band.length;
  return named || row ? under.rect : null;
}

/** A caption under the start of the widget that no widget below reads from above, unless `claimed` too. */
export function below(places: PagePlaces, r: Rect, claimed: boolean = false): Found | null {
  let best: Piece | null = null;
  let dist = Infinity;
  const reach = Math.max(40, (r.x1 - r.x0) / 2);
  for (const p of places.pieces) {
    if (places.taken.has(p) || p.rect.top < r.bottom - 2) continue;
    if (!claimed && places.claimed.has(p)) continue;
    if (p.rect.x0 < r.x0 - 2 || p.rect.x0 > r.x0 + reach) continue;
    const d = p.rect.top - r.bottom;
    if (d <= BELOW_LINES * LINE * p.size && d < dist) {
      best = p;
      dist = d;
    }
  }
  return best === null ? null : found("below", [best], best, dist, BELOW_LINES * LINE * best.size);
}

/** Whether a caption hangs right under the box, within HANG_GAP_EM: it names that box, as a part's own caption. */
export const hungBelow = (places: PagePlaces, w: PlaceWidget): boolean => {
  const b = below(places, w.rect);
  return b !== null && b.distance <= HANG_GAP_EM * b.size + 1;
};

/**
 * The line set right above a widget's band and ending left of it, as a question over the row of boxes that answers
 * it ("8. Year or period requested" over a date's boxes). The last place read.
 */
export function aboveLeft(places: PagePlaces, w: PlaceWidget): Found | null {
  const r = w.rect;
  let best: Piece | null = null;
  for (const p of places.pieces) {
    const d = r.top - p.rect.bottom;
    if (places.taken.has(p) || p.rect.x1 > r.x0 || d < -2 || d > HANG_GAP_EM * p.size + 1) continue;
    if (best === null || p.rect.bottom > best.rect.bottom) best = p;
  }
  return best === null
    ? null
    : found("above", [best], best, r.top - best.rect.bottom, HANG_GAP_EM * best.size + 1);
}

/**
 * A box under a line of words that ends in a box, from the line's left edge to that box's right one: the blank's next
 * line ("Explain the additional conditions...: [____]" over [__________]), which reads the line's words. labels.ts
 * reads it only when no place and no tooltip names the box.
 */
export function continued(places: PagePlaces, w: PlaceWidget): Found | null {
  const r = w.rect;
  const ends = (p: Piece): boolean =>
    places.widgets.some(
      (o) =>
        onBand(o.rect, p.rect) &&
        o.rect.x0 >= p.rect.x1 - 2 &&
        Math.abs(o.rect.x1 - r.x1) <= SAME_EDGE,
    );
  let best: Piece | null = null;
  for (const p of places.pieces) {
    const d = r.top - p.rect.bottom;
    if (d < -2 || d > ABOVE_LINES * LINE * p.size || Math.abs(p.rect.x0 - r.x0) > SAME_EDGE)
      continue;
    if (ends(p) && (best === null || p.rect.bottom > best.rect.bottom)) best = p;
  }
  const limit = ABOVE_LINES * LINE * (best?.size ?? 0);
  return best === null ? null : found("above", [best], best, r.top - best.rect.bottom, limit);
}

/**
 * The question an option word answers, for an option with none on its band: the nearest line over the word, within
 * QUESTION_LINES, that opens with an item and starts at or before the row's first box (`start`), as "13 Highest
 * number of employees" over the boxes captioned "Agricultural", "Household" and "Other". A line another box takes
 * as its own words is that box's.
 */
export function questionOf(places: PagePlaces, from: Piece, start: Rect): Found | null {
  const limit = QUESTION_LINES * LINE * from.size;
  const itemOf = (p: Piece): Piece | null => (ITEM.test(p.text) ? p : itemBefore(places, p));
  let best: Piece | null = null;
  for (const p of places.pieces) {
    const d = from.rect.top - p.rect.bottom;
    if (d < -1 || d > limit || places.taken.has(p) || itemOf(p) === null) continue;
    if (p.rect.x0 > start.x0 + SAME_EDGE || p.rect.x1 <= start.x0) continue;
    if (best === null || p.rect.bottom > best.rect.bottom) best = p;
  }
  if (best === null) return null;
  const item = itemOf(best);
  const pieces = item === null || item === best ? [best] : [item, best];
  return found("above", pieces, best, from.rect.top - best.rect.bottom, limit);
}
