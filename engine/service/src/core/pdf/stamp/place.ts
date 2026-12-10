// Where a stamp's text goes on each of its pages, as the page is shown. A stamp at the top or the foot sits half an inch
// from that edge, as a header and footer tool sets one, and at the side of the text block of the file's pages of its
// size (an inch from the side where they have no text), or in the middle. It keeps a quarter inch from the page's
// edge and 6 pt from the page's own text and drawings, as a printed note keeps 6 pt, moving up or down from its half
// inch, as little as keeps that room, from a quarter inch to an inch from the edge, and to the same place on every page
// of the stamp, so a run of numbers sits in one place; where no such place keeps the room on a page, it keeps the place
// the most pages share, and its fault names how near it is and the nearest place that keeps both. A stamp at a side's
// middle moves in from that side the same way.
import type { StampFault } from "@agentic-office/contracts";
import type { PageKey, Rect, StampAt } from "@agentic-office/types";
import type { ObjectDoc } from "../objects/index.ts";
import { textWidth } from "../fill/fonts.ts";
import type { PageModel, PdfModel } from "../read/index.ts";
import { bounds, drawnNote, gapTo, nearMark } from "../notes/place.ts";
import { CLEAR, edgesOf, ownContent, printedFont } from "../notes/printed.ts";
import { partsOf } from "./read.ts";

/** A stamp's place: half an inch from its edge. */
const PLACE = 36;
/** The least room between a stamp and the page's edge: a quarter inch. */
const STAMP_EDGE = 18;
/** The farthest from its edge a stamp moves to keep its room: an inch. */
const FARTHEST = 72;
/** From the side of a page with no text: an inch. */
const SIDE = 72;

export interface StampPlaced {
  readonly page: PageModel;
  readonly text: string;
  /** In display space, the text's box: its advance across, its ascent and descent down. */
  readonly box: Rect;
  /** Display points from the box's top to its baseline. */
  readonly base: number;
  readonly fault: Omit<StampFault, "page"> | null;
}

const overlaps = (a: Rect, b: Rect): boolean =>
  a.x0 < b.x1 && b.x0 < a.x1 && a.top < b.bottom && b.top < a.bottom;
const inside = (r: Rect, of: Rect): boolean => {
  const [x, y] = [(r.x0 + r.x1) / 2, (r.top + r.bottom) / 2];
  return x >= of.x0 - 1 && x <= of.x1 + 1 && y >= of.top - 1 && y <= of.bottom + 1;
};

/** What a stamp on the page keeps clear of: its own content but stamps the turn takes out, its notes and its lines. */
interface Room {
  readonly content: readonly Rect[];
  readonly lines: readonly Rect[];
  readonly area: Rect;
}

function roomOf(
  model: PdfModel,
  page: PageModel,
  gone: readonly Rect[],
  taken: readonly Rect[],
): Room {
  const content = ownContent(model, page).filter((r) => !gone.some((g) => inside(r, g)));
  const notes = model.notes.filter((n) => n.page === page.key).map((n) => drawnNote(n.rect));
  return {
    content: [...content, ...taken],
    lines: [...page.strokes, ...notes],
    area: bounds(page),
  };
}

/** The sides of the text block of the file's pages shown at the page's size; an inch in where they have no text. */
function sidesOf(
  model: PdfModel,
  page: PageModel,
): { readonly left: number; readonly right: number } {
  const { x1: w, bottom: h } = bounds(page);
  const like = model.pages.filter((p) => {
    const b = bounds(p);
    return Math.abs(b.x1 - w) < 1 && Math.abs(b.bottom - h) < 1;
  });
  const lines = like.flatMap((p) => p.lines.filter((l) => !l.invisible).map((l) => l.rect));
  if (lines.length === 0) return { left: SIDE, right: w - SIDE };
  return { left: Math.min(...lines.map((r) => r.x0)), right: Math.max(...lines.map((r) => r.x1)) };
}

/** The box of a text `w` wide and `h` high at `at`, moved `d` points in from its half inch. */
function boxAt(
  area: Rect,
  sides: { readonly left: number; readonly right: number },
  at: StampAt,
  w: number,
  h: number,
  d: number,
): Rect {
  const { row, col } = partsOf(at);
  const within = (x0: number): number =>
    Math.min(Math.max(x0, STAMP_EDGE), area.x1 - STAMP_EDGE - w);
  const x0 =
    row === "middle"
      ? col === "left"
        ? PLACE + d
        : col === "right"
          ? area.x1 - PLACE - d - w
          : (area.x1 - w) / 2
      : col === "left"
        ? within(sides.left)
        : col === "right"
          ? within(sides.right - w)
          : (area.x1 - w) / 2;
  const top =
    row === "top"
      ? PLACE + d
      : row === "bottom"
        ? area.bottom - PLACE - d - h
        : (area.bottom - h) / 2;
  return { x0, top, x1: x0 + w, bottom: top + h };
}

/** Points from the page's nearest edge, and from its content, of a box. */
function roomOfBox(room: Room, box: Rect): { readonly edge: number; readonly clear: number } {
  const a = room.area;
  const edge = Math.min(box.x0 - a.x0, box.top - a.top, a.x1 - box.x1, a.bottom - box.bottom);
  const clear = room.content.length === 0 ? Infinity : gapTo(box, room.content);
  const crossed = room.lines.some((l) => overlaps(l, box));
  return { edge, clear: crossed ? 0 : clear };
}

const keeps = (room: Room, box: Rect): boolean => {
  const r = roomOfBox(room, box);
  return r.edge >= STAMP_EDGE - 0.01 && r.clear >= CLEAR - 0.01;
};

/** The nearest place on the page that keeps both rooms, as a shift from the box; null when there is none. */
function freeOf(model: PdfModel, page: PageModel, room: Room, box: Rect): StampFault["free"] {
  const halos = room.content.map((r) => ({
    x0: r.x0 - CLEAR,
    top: r.top - CLEAR,
    x1: r.x1 + CLEAR,
    bottom: r.bottom + CLEAR,
  }));
  const size = { w: box.x1 - box.x0, h: box.bottom - box.top };
  const reach = Math.max(room.area.x1, room.area.bottom);
  const near = nearMark(model, page, box, size, [...halos, ...edgesOf(page, STAMP_EDGE)], reach);
  if (near === null) return null;
  return { right: near.place.box.x0 - box.x0, down: near.place.box.top - box.top };
}

/** How near a box lies to the page's edge and content, past the room a stamp keeps; null when it keeps it. */
function faultOf(
  model: PdfModel,
  page: PageModel,
  room: Room,
  box: Rect,
): Omit<StampFault, "page"> | null {
  const r = roomOfBox(room, box);
  const short = {
    edge: r.edge < STAMP_EDGE - 0.5 ? r.edge : null,
    clear: r.clear < CLEAR - 0.5 ? r.clear : null,
  };
  return short.edge === null && short.clear === null
    ? null
    : { ...short, free: freeOf(model, page, room, box) };
}

/**
 * A stamp printed where the one it replaces was: how near it lies to the page's edge and content. `gone`: the boxes of
 * stamps the turn takes out of the page; `taken`: the boxes this turn's stamps already hold on it.
 */
export function faultAt(
  model: PdfModel,
  page: PageModel,
  box: Rect,
  gone: readonly Rect[],
  taken: readonly Rect[],
): Omit<StampFault, "page"> | null {
  return faultOf(model, page, roomOf(model, page, gone, taken), box);
}

export interface StampInput {
  readonly pages: readonly PageKey[];
  readonly texts: readonly string[];
  readonly at: StampAt;
  readonly size: number;
}

/** The moves from a stamp's half inch, nearest first, inward before outward: to an inch, and to a quarter inch. */
const MOVES: readonly number[] = Array.from(
  { length: FARTHEST - STAMP_EDGE + 1 },
  (_, k) => k + STAMP_EDGE - PLACE,
).sort((a, b) => Math.abs(a) - Math.abs(b) || b - a);

/**
 * Each page's place for the stamp: moved from its half inch by the least distance that keeps the room on every page,
 * else by the least that keeps it on the most pages. `gone`: the boxes of stamps the turn takes out, by page; `taken`:
 * the boxes this turn's stamps already hold.
 */
export function placeStamp(
  model: PdfModel,
  doc: ObjectDoc,
  s: StampInput,
  gone: ReadonlyMap<PageKey, readonly Rect[]>,
  taken: ReadonlyMap<PageKey, readonly Rect[]>,
): StampPlaced[] {
  const font = printedFont(doc);
  const [ascent, descent] = [(font.ascent / 1000) * s.size, (-font.descent / 1000) * s.size];
  const laid = s.pages.flatMap((key, k) => {
    const page = model.pages.find((p) => p.key === key);
    const text = s.texts[k] ?? "";
    if (page === undefined) return [];
    const w = textWidth(font, font.encode(text).codes, s.size);
    const room = roomOf(model, page, gone.get(key) ?? [], taken.get(key) ?? []);
    return [{ page, text, w, room, sides: sidesOf(model, page) }];
  });
  const box = (l: (typeof laid)[number], d: number): Rect =>
    boxAt(l.room.area, l.sides, s.at, l.w, ascent + descent, d);
  const moves = s.at === "centre" ? [0] : MOVES;
  const counts = moves.map((d) => laid.filter((l) => keeps(l.room, box(l, d))).length);
  const most = Math.max(...counts);
  const d = most === 0 ? 0 : (moves[counts.indexOf(most)] ?? 0);
  return laid.map((l) => {
    const at = box(l, d);
    return {
      page: l.page,
      text: l.text,
      box: at,
      base: ascent,
      fault: faultOf(model, l.page, l.room, at),
    };
  });
}

/** How far a stamp moved from its half inch, inward positive: the same on each of its pages. */
export function moveOf(placed: readonly StampPlaced[], at: StampAt): number {
  const first = placed[0];
  if (first === undefined) return 0;
  const area = bounds(first.page);
  const b = first.box;
  const { row, col } = partsOf(at);
  if (row === "top") return b.top - PLACE;
  if (row === "bottom") return area.bottom - PLACE - b.bottom;
  if (col === "left") return b.x0 - PLACE;
  return col === "right" ? area.x1 - PLACE - b.x1 : 0;
}
