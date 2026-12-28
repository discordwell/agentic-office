// Where a page's number goes: at its edge, as a header and footer tool sets one, and where the page prints something
// there, a little nearer to the edge or further from it, at one height on as many pages as can be. On a dark ground it is
// white.
import type { StampAt } from "@agentic-office/types";
import { point, times, walkContent } from "../content/walk.ts";
import { textWidth, type DrawFont } from "../fill/fonts.ts";
import type { ObjectDoc } from "../objects/index.ts";
import { annotsOf, arrayAt, numbers } from "../read/index.ts";
import { contentStreams, displaySize, toDisplayPoint, type PageNode } from "../read/pages.ts";
import { partsOf } from "../stamp/read.ts";

export const NUMBER_SIZE = 10;
/** How far its near side is from the edge, the usual first; and the room it keeps from other words. */
const OFF = [30, 24, 18, 36, 42, 48, 54, 60, 12];
const [SIDE, CLEAR] = [36, 3];
/** What a number keeps from the edge of the smallest page. */
const LEAST = 2;

interface Box {
  readonly x0: number;
  readonly top: number;
  readonly x1: number;
  readonly bottom: number;
}
const meet = (a: Box, b: Box): boolean => a.x0 < b.x1 + CLEAR && b.x0 < a.x1 + CLEAR && a.top < b.bottom + CLEAR && b.top < a.bottom + CLEAR;

/** The box, as the page is shown, round points of its own space. */
function shownBox(page: PageNode, points: readonly { readonly x: number; readonly y: number }[]): Box {
  const at = points.map((p) => toDisplayPoint(page, p.x, p.y));
  const [xs, ys] = [at.map((p) => p.x), at.map((p) => p.y)];
  return { x0: Math.min(...xs), x1: Math.max(...xs), top: Math.min(...ys), bottom: Math.max(...ys) };
}
const corners = ([x0 = 0, y0 = 0, x1 = 0, y1 = 0]: readonly number[]): { x: number; y: number }[] => [{ x: x0, y: y0 }, { x: x1, y: y1 }];

interface Printed {
  /** The boxes of its words, and of its fields and marks, which lie over all that it prints. */
  readonly taken: readonly Box[];
  /** The areas it fills, the last on top, and how light each is; null where that is not known. */
  readonly areas: readonly { readonly box: Box; readonly light: number | null }[];
}

/** What shows on a page that a number could lie on. */
function printedOn(doc: ObjectDoc, page: PageNode): Printed {
  const out: Box[] = annotsOf(doc, [page]).flatMap(({ ref, subtype }) => (subtype === "Link" || subtype === "Popup" ? [] : [shownBox(page, corners(numbers(doc, { t: "array", v: arrayAt(doc, { t: "ref", v: ref }, "Rect") }) ?? []))]));
  const areas: Printed["areas"][number][] = [];
  const data = contentStreams(doc, page).map((ref) => doc.decoded(ref));
  walkContent(doc, data, page.resources, {
    mark: () => undefined,
    path: ({ filled }) => {
      if (filled !== null) areas.push({ box: shownBox(page, corners(filled.box)), light: filled.light });
    },
    paint: () => undefined,
    enters: () => true,
    show: (s) => {
      const { size, rise, font } = s.state;
      if (s.width === 0) return;
      const [up, down] = [((font?.ascent ?? 800) / 1000) * size, ((font?.descent ?? -200) / 1000) * size];
      const end = times([1, 0, 0, 1, s.width, 0], s.start);
      out.push(shownBox(page, [point(s.start, 0, rise + up), point(s.start, 0, rise + down), point(end, 0, rise + up), point(end, 0, rise + down)]));
    },
  });
  return { taken: out, areas };
}

/** Below this a ground is dark, and what is printed on it is white. */
const DARK = 0.5;
const isDark = ({ areas }: Printed, b: Box): boolean => {
  const [x, y] = [(b.x0 + b.x1) / 2, (b.top + b.bottom) / 2];
  const under = areas.findLast(({ box: a }) => a.x0 <= x && x <= a.x1 && a.top <= y && y <= a.bottom);
  return under !== undefined && under.light !== null && under.light < DARK;
};

export interface NumberPlace {
  readonly box: Box;
  /** From the box's top down to the baseline. */
  readonly base: number;
  /** It lies over words of the page, or under a field, as there is no room there. */
  readonly over: boolean;
  /** The page is too small for it. */
  readonly cut: boolean;
  readonly white: boolean;
}

function boxAt(page: PageNode, at: StampAt, text: string, font: DrawFont, off: number): Box {
  const { w, h } = displaySize(page);
  const { row, col } = partsOf(at);
  const wide = textWidth(font, font.encode(text).codes, NUMBER_SIZE);
  const high = ((font.ascent - font.descent) / 1000) * NUMBER_SIZE;
  const inside = (at: number, long: number, room: number): number => Math.max(LEAST, Math.min(at, room - long - LEAST));
  const x0 = inside(col === "left" ? SIDE : col === "right" ? w - SIDE - wide : (w - wide) / 2, wide, w);
  const top = inside(row === "top" ? off : row === "bottom" ? h - off - high : (h - high) / 2, high, h);
  return { x0, top, x1: x0 + wide, bottom: top + high };
}

/** A place for each page's number. */
export function numberPlaces(doc: ObjectDoc, pages: readonly PageNode[], texts: readonly string[], at: StampAt, font: DrawFont): NumberPlace[] {
  const printed = pages.map((page) => printedOn(doc, page));
  const free = pages.map((page, k) => {
    const { taken } = printed[k] ?? { taken: [] };
    return new Set(OFF.filter((off) => !taken.some((b) => meet(b, boxAt(page, at, texts[k] ?? "", font, off)))));
  });
  const usual = OFF.toSorted((a, b) => free.filter((f) => f.has(b)).length - free.filter((f) => f.has(a)).length)[0] ?? 30;
  return pages.map((page, k) => {
    const own = free[k] ?? new Set<number>();
    const off = own.has(usual) ? usual : (OFF.find((o) => own.has(o)) ?? usual);
    const box = boxAt(page, at, texts[k] ?? "", font, off);
    const { w, h } = displaySize(page);
    const on = printed[k];
    return { box, base: (font.ascent / 1000) * NUMBER_SIZE, over: own.size === 0, cut: box.x1 > w || box.bottom > h, white: on !== undefined && isDark(on, box) };
  });
}
