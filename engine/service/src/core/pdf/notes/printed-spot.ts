// The way out a refused printed note names: a height of its page, `printed on page 3, 40% down: ...`, at which its whole
// text has room, tried as the next save would place it, with the save's other printed notes on that page; and the one
// the receipt names for a note that runs down beside rows it is not about, where it stands beside no row.
import type { PageKey, Rect } from "@agentic-office/types";
import type { ObjectDoc } from "../objects/index.ts";
import { displaySize, type PageModel, type PdfModel } from "../read/index.ts";
import { besideNone, roomBetween, rowsOf } from "./level.ts";
import { GAP, placeAfter, placeSave, type PrintAsk } from "./printed-place.ts";
import { heightOf, LEAST_SIZE } from "./printed.ts";

/**
 * A spot of a page `down` of the way from its top, near its right edge: a mark at the very top or foot would cross the
 * page's edge, so it keeps an icon's height clear of both.
 */
export function spotPoint(page: PageModel, down: number): { x: number; top: number } {
  const { w, h } = displaySize(page);
  return { x: Math.max(0, w - 44), top: Math.min(h - 48, Math.max(24, down * h)) };
}

/** The height, in points, a note at a point of a page is held level with. */
export const POINT = 10;

/** What a note at a point of a page, with no words there, is about. */
export const pointRect = (x: number, top: number): Rect => ({ x0: x, top, x1: x + 1, bottom: top + POINT });

/** The point a printed box at a place of its page alone was set by, from the box: near its right end, level with its top. */
export const pointBy = (box: Rect): Rect => pointRect(box.x1 + GAP, box.top + 0.5);

/** The heights tried, in percent of the page's: a line's height or two apart on a letter page's. */
const HEIGHTS: readonly number[] = Array.from({ length: 19 }, (_, k) => 5 * (k + 1));

/** The heights of a page in percent, the nearest to what `ask` marks first. */
const heightsBy = ({ page, target }: PrintAsk): number[] => {
  const off = (percent: number): number =>
    Math.abs(spotPoint(page, percent / 100).top - target.top);
  return [...HEIGHTS].sort((a, b) => off(a) - off(b));
};
/** `ask`'s text at a height of its page. */
function askAt({ page, text }: PrintAsk, percent: number): PrintAsk {
  const { x, top } = spotPoint(page, percent / 100);
  return { page, target: pointRect(x, top), text, box: false };
}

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
  const others = asks.filter((a, k) => k !== i && a.page === ask.page);
  const found = heightsBy(ask).find((percent) => {
    const placed = placeSave(model, doc, [...others, askAt(ask, percent)], kept).placed.at(-1);
    return placed !== undefined && "box" in placed && !placed.outside;
  });
  return found ?? null;
}

/**
 * The percent down the page nearest what `ask` marks at which its whole text stands beside no row, up to `size` and
 * clear of `taken`, the page's marks after the save, with its box there; null where no height has that.
 */
export function clearSpot(
  model: PdfModel,
  doc: ObjectDoc,
  ask: PrintAsk,
  taken: readonly Rect[],
  size: number,
): { readonly percent: number; readonly box: Rect } | null {
  const rows = rowsOf(ask.page);
  const line = heightOf(LEAST_SIZE, 1);
  for (const percent of heightsBy(ask)) {
    const at = askAt(ask, percent);
    if (!roomBetween(rows, at.target.top, at.target.bottom, line)) continue;
    const p = placeAfter(model, doc, at, taken, size);
    if (p !== null && !p.outside && besideNone(rows, p.box)) return { percent, box: p.box };
  }
  return null;
}
