// Where a note's mark goes: beside what it is about, level with it on its row or in a margin, else the nearest free
// place in line with it, covering no printed text (a scan's text layer counts), no field's box, filled or empty, since
// a person may fill it later, no image short of a page scan, no filled shape, black box or drawn line, and no other
// note. Where the page has no free place, the mark goes over its content; either way the receipt says where. The note
// still points at what it is about: its /NM names a field or a black box, its /QuadPoints hold quoted words (write.ts).
// Display space.
import type { Rect } from "@agentic-office/types";
import type { PageModel, PdfModel } from "../read/index.ts";

/** The side of a note's icon, its /Rect, in points: PDFium draws the icon's appearance over it. */
export const ICON = 20;
/**
 * The square kept free for it from the /Rect's top left: PDFKit, Preview's engine, draws a text note's icon about 23
 * points square from that corner whatever the /Rect's size.
 */
export const FOOT = 24;
/** How far under a printed note's top the middle of its first line of text sits, in points (printed.ts). */
export const FIRST_LINE = 8;
/** Between a mark and the text beside it, and the least room left to the page's edge. */
const GAP = 4;
export const EDGE = 4;
/** A page image at least this share of the page is the page itself, a scan: its words are its text layer's. */
const SCAN = 0.6;
/** How far from the target a mark that finds no margin may go, and the step of that search. */
const NEAR = 216;
const STEP = 3;
/** A mark level with what it is about and at most this far from it is beside it, as the receipt says. */
export const BESIDE = 36;
/**
 * The share of a text's size its box is grown by above and below as ink: a reader's line, and a closer one for an icon
 * at the place it marks between two lines (an icon is FOOT points square).
 */
const LEAD = 1 / 5;
const TIGHT = 1 / 12;

/**
 * Where a mark went: just after its quoted words or their line ("words"), a margin level with its target, level with it
 * on its row ("beside"), the nearest free space, or over the page's content; "as_icon", a printed note no free space
 * near it held, written as a sticky note instead (write.ts); "after", at the place after its words it marks; "reply",
 * next to the note a reply answers (reply.ts); "inside", a printed note written in a place the page prints for an
 * answer (inside.ts).
 */
export type MarkWhere =
  | "words"
  | "margin"
  | "beside"
  | "near"
  | "over"
  | "as_icon"
  | "after"
  | "reply"
  | "inside";
export interface MarkPlace {
  readonly page: PageModel;
  /** The display rectangle the mark is kept free in. */
  readonly box: Rect;
  readonly where: MarkWhere;
}
export interface MarkSize {
  readonly w: number;
  readonly h: number;
}

const overlaps = (a: Rect, b: Rect): boolean =>
  a.x0 < b.x1 && b.x0 < a.x1 && a.top < b.bottom && b.top < a.bottom;

/** The distance between two rectangles, 0 when they touch or overlap. */
const gapOf = (a: Rect, b: Rect): number =>
  Math.hypot(
    Math.max(0, b.x0 - a.x1, a.x0 - b.x1),
    Math.max(0, b.top - a.bottom, a.top - b.bottom),
  );

/** The page's size in display space: the crop box, turned by /Rotate. */
export function bounds(page: PageModel): Rect {
  const [x0, y0, x1, y1] = page.boxes.crop;
  const turned = page.rotate === 90 || page.rotate === 270;
  return { x0: 0, top: 0, x1: turned ? y1 - y0 : x1 - x0, bottom: turned ? x1 - x0 : y1 - y0 };
}

/** A note as PDFKit draws it: at least the FOOT square from its top left. */
export const drawnNote = (r: Rect): Rect => ({
  x0: r.x0,
  top: r.top,
  x1: Math.max(r.x1, r.x0 + FOOT),
  bottom: Math.max(r.bottom, r.top + FOOT),
});

/**
 * The page's printed text and stamps, every field's box, its filled shapes, its black boxes and its drawn lines: what
 * parts a page's rows and lines, so a mark across them from its target reads as about another one. A black box drawn
 * as thin strips and a table's grid lines count, so no note covers them.
 */
function wallsOn(model: PdfModel, page: PageModel, lead = LEAD): Rect[] {
  // PDFium's character boxes are the glyphs' own; a reader's line is taller, by about a fifth of the size each way.
  const text = page.lines.flatMap((l) =>
    l.spans.map((s) => ({
      x0: s.rect.x0 - 1,
      top: s.rect.top - s.size * lead,
      x1: s.rect.x1 + 1,
      bottom: s.rect.bottom + s.size * lead,
    })),
  );
  const boxes = (model.form?.fields ?? []).flatMap((f) =>
    f.widgets.filter((w) => w.page === page.key).map((w) => w.rect),
  );
  // A shaded bar or box is drawn content too: a printed note set on one reads as part of the form.
  const dark = page.darkBoxes.map((b) => b.rect);
  // A stamp is printed text too, though the page's lines leave it out (read/page-read.ts).
  const stamps = page.stamps.map((s) => s.rect);
  return [...text, ...stamps, ...boxes, ...page.fills, ...dark, ...page.strokes];
}

/** The walls and the page's images short of a scan: what the margins lie outside of; `lead` 0 keeps text to its glyphs. */
export const contentOn = (model: PdfModel, page: PageModel, lead: number = LEAD): Rect[] => [
  ...wallsOn(model, page, lead),
  ...page.images.filter((i) => i.covers < SCAN).map((i) => i.rect),
];

/** What a mark must not cover: the page's content, every note it holds and the marks this update already placed. */
function inkOn(model: PdfModel, page: PageModel, taken: readonly Rect[], lead = LEAD): Rect[] {
  const notes = model.notes.filter((n) => n.page === page.key).map((n) => drawnNote(n.rect));
  return [...contentOn(model, page, lead), ...notes, ...taken];
}

interface Search {
  readonly ink: readonly Rect[];
  /** What may not lie between a mark straight above or below its target and the target (wallsOn). */
  readonly walls: readonly Rect[];
  readonly area: Rect;
  readonly target: Rect;
  readonly size: MarkSize;
  /** How far from the target the nearest free place is looked for. */
  readonly reach: number;
}

const at = (s: Search, x0: number, top: number): Rect => ({
  x0,
  top,
  x1: x0 + s.size.w,
  bottom: top + s.size.h,
});

const free = (s: Search, c: Rect): boolean =>
  c.x0 >= s.area.x0 + EDGE &&
  c.top >= s.area.top + EDGE &&
  c.x1 <= s.area.x1 - EDGE &&
  c.bottom <= s.area.bottom - EDGE &&
  !s.ink.some((i) => overlaps(c, i));

/** Where a mark is level with a line: an icon by its middle, a printed box by its first line of text. */
const anchorOf = (s: Search): number => (s.size.h > FOOT ? FIRST_LINE : s.size.h / 2);

/**
 * The tops that keep a mark level with the target's first line, its own band, not its paragraph's: the mark's middle
 * on the line's middle, then a point up and down at a time while it stays on the line. A margin icon that may drift a
 * mark's height can sit a line below its heading, or between two names nearer the wrong one.
 */
function levels(s: Search): number[] {
  const bottom = Math.min(s.target.bottom, s.target.top + FOOT);
  const half = Math.max(1, (bottom - s.target.top) / 2);
  const top = s.target.top + half - anchorOf(s);
  const out = [top];
  for (let d = 1; d <= half; d++) out.push(top - d, top + d);
  return out;
}

/** The first free place at x0 among the target's levels. */
const levelAt = (s: Search, x0: number): Rect | null =>
  levels(s)
    .map((top) => at(s, x0, top))
    .find((c) => free(s, c)) ?? null;

/** The left and right ends of `rects` across the page. */
const ends = (rects: readonly Rect[], from: Rect): { left: number; right: number } =>
  rects.reduce((e, r) => ({ left: Math.min(e.left, r.x0), right: Math.max(e.right, r.x1) }), {
    left: from.x0,
    right: from.x1,
  });

/**
 * Left of the page's content or right of it, the side nearer the target first; then the ends of the target's own row,
 * where a line elsewhere on the page runs into the margin.
 */
function inMargin(s: Search, content: readonly Rect[]): Rect | null {
  const page = ends(content, s.target);
  const leftFirst = s.target.x0 - page.left <= page.right - s.target.x1;
  const band = s.ink.filter(
    (r) => r.top < s.target.bottom + FOOT && r.bottom > s.target.top - FOOT,
  );
  const row = ends(band, s.target);
  const sides = (e: { left: number; right: number }): number[] =>
    leftFirst ? [e.left - GAP - s.size.w, e.right + GAP] : [e.right + GAP, e.left - GAP - s.size.w];
  for (const x0 of [...sides(page), ...sides(row)]) {
    const c = levelAt(s, x0);
    if (c !== null) return c;
  }
  return null;
}

/** Level with the target: the middle of either lies within the other's height. */
function level(c: Rect, t: Rect): boolean {
  const [cm, tm] = [(c.top + c.bottom) / 2, (t.top + t.bottom) / 2];
  return (cm >= t.top && cm <= t.bottom) || (tm >= c.top && tm <= c.bottom);
}

/**
 * In line with the target: level with it, or straight above or below it with no wall between (two rows below their
 * box or under the next line of text read as about those).
 */
function inLine(s: Search, c: Rect): boolean {
  const t = s.target;
  if (level(c, t)) return true;
  const [x0, x1] = [Math.max(c.x0, t.x0), Math.min(c.x1, t.x1)];
  if (x0 >= x1) return false;
  const gap =
    c.top >= t.bottom
      ? { x0, x1, top: t.bottom, bottom: c.top }
      : { x0, x1, top: c.bottom, bottom: t.top };
  return !s.walls.some((w) => !overlaps(w, t) && overlaps(w, gap));
}

/**
 * The free place nearest the target within the search's reach, a place in line with it before one off to a side,
 * the one most level with it among equals, with how near it is counted that way; with `row`, only places level with
 * its first line (levels), as beside a box on its own row.
 */
function nearest(s: Search, row: boolean): { rect: Rect; d: number } | null {
  let best: { rect: Rect; d: number; dy: number } | null = null;
  const t = s.target;
  const [left, right] = [Math.max(s.area.x0, t.x0 - s.reach), Math.min(s.area.x1, t.x1 + s.reach)];
  const [high, low] = [
    Math.max(s.area.top, t.top - s.reach),
    Math.min(s.area.bottom, t.bottom + s.reach),
  ];
  const tops: number[] = [];
  if (row) tops.push(...levels(s));
  else for (let top = high; top <= low - s.size.h; top += STEP) tops.push(top);
  for (let x0 = left; x0 <= right - s.size.w; x0 += STEP)
    for (const top of tops) {
      const c = at(s, x0, top);
      // Never inside what it is about, such as a heading's tab gap.
      if (!free(s, c) || overlaps(c, t)) continue;
      // Off to a side counts the reach more, so any place in line within reach comes first.
      const d = Math.round(gapOf(c, t)) + (inLine(s, c) ? 0 : s.reach);
      const dy = Math.abs(top - t.top);
      if (best === null || d < best.d || (d === best.d && dy < best.dy)) best = { rect: c, d, dy };
    }
  return best === null ? null : { rect: best.rect, d: best.d };
}

function searchOf(
  model: PdfModel,
  page: PageModel,
  target: Rect,
  size: MarkSize,
  taken: readonly Rect[],
  reach = NEAR,
  lead = LEAD,
): Search {
  // Only what lies near enough to matter is kept, beside what bounds the margins: a dense page has thousands.
  const near = {
    x0: -Infinity,
    top: target.top - reach - size.h,
    x1: Infinity,
    bottom: target.bottom + reach + size.h,
  };
  const ink = inkOn(model, page, taken, lead).filter((r) => overlaps(r, near));
  const walls = wallsOn(model, page, lead).filter((r) => overlaps(r, near));
  return { ink, walls, area: bounds(page), target, size, reach };
}

/**
 * A mark beside its target: the nearer of a margin level with it and a place level with it on its row within reach;
 * null when neither has room. The margin does not simply come first: there a note can sit in small type inches from a
 * box that has room beside it on its own row.
 */
export function besideMark(
  model: PdfModel,
  page: PageModel,
  target: Rect,
  size: MarkSize,
  taken: readonly Rect[],
): MarkPlace | null {
  const s = searchOf(model, page, target, size, taken);
  const found = [
    { box: inMargin(s, contentOn(model, page)), where: "margin" as const },
    { box: nearest(s, true)?.rect ?? null, where: "beside" as const },
  ].flatMap((c) => (c.box === null ? [] : [{ page, box: c.box, where: c.where }]));
  return found.sort((a, b) => gapOf(a.box, target) - gapOf(b.box, target))[0] ?? null;
}

/**
 * Where a mark of `size` about `target` goes on `page`, beside `taken`, the marks this update already placed: beside
 * it, else the nearest free space within `reach` points, else level with it at the page's left edge, over the content.
 */
export function placeMark(
  model: PdfModel,
  page: PageModel,
  target: Rect,
  size: MarkSize,
  taken: readonly Rect[],
  reach: number = NEAR,
): MarkPlace {
  const beside = besideMark(model, page, target, size, taken);
  if (beside !== null) return beside;
  const near = nearMark(model, page, target, size, taken, reach);
  if (near !== null) return near.place;
  const bottom = bounds(page).bottom;
  const top = Math.min(Math.max(target.top, EDGE), bottom - EDGE - size.h);
  return { page, box: { x0: EDGE, top, x1: EDGE + size.w, bottom: top + size.h }, where: "over" };
}

/**
 * The free place nearest the target within `reach`, in line with it before off to a side, and how near it is when
 * places are compared: one off to a side counts the reach more; null when none.
 */
export function nearMark(
  model: PdfModel,
  page: PageModel,
  target: Rect,
  size: MarkSize,
  taken: readonly Rect[],
  reach: number = NEAR,
): { readonly place: MarkPlace; readonly d: number } | null {
  const near = nearest(searchOf(model, page, target, size, taken, reach), false);
  return near === null ? null : { place: { page, box: near.rect, where: "near" }, d: near.d };
}

/**
 * An icon just after its quoted words, else just after the end of their line, level with that line and covering no
 * text; null when neither is free. An icon in the page margin sits far from a short line it is about.
 */
export function atWords(
  model: PdfModel,
  page: PageModel,
  words: readonly Rect[],
  size: MarkSize,
  taken: readonly Rect[],
): MarkPlace | null {
  const last = words.at(-1);
  if (last === undefined) return null;
  const line = page.lines.find((l) => overlaps(l.rect, last))?.rect ?? last;
  const xs = [last.x1 + GAP, line.x1 + GAP];
  return levelWith(model, page, last, xs, size, taken, { where: "words", lead: LEAD });
}

/**
 * An icon at the place just after quoted words: level with that place, between their line and the next when they end
 * it, else level with their line, just after them, clear of the glyphs of the lines around it; null when neither is
 * free.
 */
export function atPlace(
  model: PdfModel,
  page: PageModel,
  place: Rect,
  words: readonly Rect[],
  size: MarkSize,
  taken: readonly Rect[],
): MarkPlace | null {
  const last = words.at(-1) ?? place;
  const as = { where: "after", lead: TIGHT } as const;
  return (
    levelWith(model, page, place, [place.x0 + GAP], size, taken, as) ??
    levelWith(model, page, last, [last.x1 + GAP], size, taken, as)
  );
}

/** The first free place level with `target` with its left edge at one of `xs`; null when none is free. */
function levelWith(
  model: PdfModel,
  page: PageModel,
  target: Rect,
  xs: readonly number[],
  size: MarkSize,
  taken: readonly Rect[],
  as: { readonly where: MarkWhere; readonly lead: number },
): MarkPlace | null {
  const where = as.where;
  const s = searchOf(model, page, target, size, taken, NEAR, as.lead);
  for (const x0 of xs) {
    const c = levelAt(s, x0);
    if (c !== null) return { page, box: c, where };
  }
  return null;
}

/** The distance from a mark to the nearest of the rectangles it is about, in points. */
export const gapTo = (box: Rect, about: readonly Rect[]): number =>
  Math.min(...about.map((r) => gapOf(box, r)));

/** The widest room the page's margins leave beside its content and `target`, for a mark's width. */
export function marginRoom(model: PdfModel, page: PageModel, target: Rect): number {
  const e = ends(contentOn(model, page), target);
  const area = bounds(page);
  return Math.max(0, e.left - GAP - EDGE - area.x0, area.x1 - EDGE - GAP - e.right);
}
