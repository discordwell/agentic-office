// The way out a refused printed note names: a height of its page, `printed on page 3, 40% down: ...`, at which its whole
// text has room, tried as the next save would place it, with the save's other printed notes on that page.
import type { PageKey, Rect } from "@agentic-office/types";
import type { ObjectDoc } from "../objects/index.ts";
import { displaySize, type PageModel, type PdfModel } from "../read/index.ts";
import { placeSave, type PrintAsk } from "./printed-place.ts";

/**
 * A spot of a page `down` of the way from its top, near its right edge: a mark at the very top or foot would cross the
 * page's edge, so it keeps an icon's height clear of both.
 */
export function spotPoint(page: PageModel, down: number): { x: number; top: number } {
  const { w, h } = displaySize(page);
  return { x: Math.max(0, w - 44), top: Math.min(h - 48, Math.max(24, down * h)) };
}

/** What a note at a point of a page, with no words there, is about. */
export const pointRect = (x: number, top: number): Rect => ({ x0: x, top, x1: x + 1, bottom: top + 10 });

/** The heights tried, in percent of the page's: a line's height or two apart on a letter page's. */
const HEIGHTS: readonly number[] = Array.from({ length: 19 }, (_, k) => 5 * (k + 1));

/** The percent down the page nearest what `asks[i]` marks at which its whole text has room; null where none has. */
export function freeSpot(
  model: PdfModel,
  doc: ObjectDoc,
  asks: readonly PrintAsk[],
  i: number,
  kept: ReadonlyMap<PageKey, number>,
): number | null {
  const ask = asks[i];
  if (ask === undefined) return null;
  const { page, text } = ask;
  const others = asks.filter((a, k) => k !== i && a.page === page);
  const off = (percent: number): number =>
    Math.abs(spotPoint(page, percent / 100).top - ask.target.top);
  const near = [...HEIGHTS].sort((a, b) => off(a) - off(b));
  const found = near.find((percent) => {
    const { x, top } = spotPoint(page, percent / 100);
    const at = { page, target: pointRect(x, top), text, box: false };
    const placed = placeSave(model, doc, [...others, at], kept).placed.at(-1);
    return placed !== undefined && "box" in placed && !placed.outside;
  });
  return found ?? null;
}
