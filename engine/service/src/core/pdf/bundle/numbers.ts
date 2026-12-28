// Where a page's number goes: at its edge, as a header and footer tool sets one, and where the page prints something
// there, a little nearer to the edge or further from it, at one height on as many pages as can be.
import type { StampAt } from "@agentic-office/types";
import { point, times, walkContent } from "../content/walk.ts";
import { textWidth, type DrawFont } from "../fill/fonts.ts";
import type { ObjectDoc } from "../objects/index.ts";
import { contentStreams, displaySize, toDisplayPoint, type PageNode } from "../read/pages.ts";
import { partsOf } from "../stamp/read.ts";

export const NUMBER_SIZE = 10;
/** How far its near side is from the edge, the usual first; and the room it keeps from other words. */
const OFF = [30, 24, 18, 36, 42, 48, 54, 60, 12];
const [SIDE, CLEAR] = [36, 3];

interface Box {
  readonly x0: number;
  readonly top: number;
  readonly x1: number;
  readonly bottom: number;
}
const meet = (a: Box, b: Box): boolean => a.x0 < b.x1 + CLEAR && b.x0 < a.x1 + CLEAR && a.top < b.bottom + CLEAR && b.top < a.bottom + CLEAR;

/** The boxes of the words a page prints, as it is shown. */
function wordsOn(doc: ObjectDoc, page: PageNode): Box[] {
  const out: Box[] = [];
  const data = contentStreams(doc, page).map((ref) => doc.decoded(ref));
  walkContent(doc, data, page.resources, {
    mark: () => undefined,
    paint: () => undefined,
    enters: () => true,
    show: (s) => {
      const { size, rise, font } = s.state;
      if (s.width === 0) return;
      const [up, down] = [((font?.ascent ?? 800) / 1000) * size, ((font?.descent ?? -200) / 1000) * size];
      const end = times([1, 0, 0, 1, s.width, 0], s.start);
      const at = [point(s.start, 0, rise + up), point(s.start, 0, rise + down), point(end, 0, rise + up), point(end, 0, rise + down)].map((p) => toDisplayPoint(page, p.x, p.y));
      const [xs, ys] = [at.map((p) => p.x), at.map((p) => p.y)];
      out.push({ x0: Math.min(...xs), x1: Math.max(...xs), top: Math.min(...ys), bottom: Math.max(...ys) });
    },
  });
  return out;
}

export interface NumberPlace {
  readonly box: Box;
  /** From the box's top down to the baseline. */
  readonly base: number;
  /** It lies over words of the page, which has no room there. */
  readonly over: boolean;
}

function boxAt(page: PageNode, at: StampAt, text: string, font: DrawFont, off: number): Box {
  const { w, h } = displaySize(page);
  const { row, col } = partsOf(at);
  const wide = textWidth(font, font.encode(text).codes, NUMBER_SIZE);
  const high = ((font.ascent - font.descent) / 1000) * NUMBER_SIZE;
  const x0 = col === "left" ? SIDE : col === "right" ? w - SIDE - wide : (w - wide) / 2;
  const top = row === "top" ? off : row === "bottom" ? h - off - high : (h - high) / 2;
  return { x0, top, x1: x0 + wide, bottom: top + high };
}

/** A place for each page's number. */
export function numberPlaces(doc: ObjectDoc, pages: readonly PageNode[], texts: readonly string[], at: StampAt, font: DrawFont): NumberPlace[] {
  const free = pages.map((page, k) => {
    const words = wordsOn(doc, page);
    return new Set(OFF.filter((off) => !words.some((b) => meet(b, boxAt(page, at, texts[k] ?? "", font, off)))));
  });
  const usual = OFF.toSorted((a, b) => free.filter((f) => f.has(b)).length - free.filter((f) => f.has(a)).length)[0] ?? 30;
  return pages.map((page, k) => {
    const own = free[k] ?? new Set<number>();
    const off = own.has(usual) ? usual : (OFF.find((o) => own.has(o)) ?? usual);
    return { box: boxAt(page, at, texts[k] ?? "", font, off), base: (font.ascent / 1000) * NUMBER_SIZE, over: own.size === 0 };
  });
}
