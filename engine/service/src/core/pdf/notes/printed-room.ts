// A printed note about what a room of ruled lines holds, as a drawing's room holds its name, goes inside that room:
// level with its line where it fits there, else beside or under what it marks, nearest first, else over it. On a
// drawing the page's free space level with a name lies in the rooms beside it, and a note there reads as about them. A
// room is the nearest box ruled on all four sides past what the note marks, or past the small box drawn around it, with
// no line inside it from side to side, little text and under a quarter of the page; a table's column between two rules,
// which holds a row of entries above and below what the note marks, is none, and a tag's box beside a name, which holds
// its number, is no wall. Where the note has no place inside, it goes beside the room as any note goes beside its line,
// unless that place lies inside another room, where it would read as about what that room holds (printed-place.ts).
// Display space.
import type { Rect } from "@agentic-office/types";
import type { DrawFont } from "../fill/fonts.ts";
import { segmentsOf, SLACK, type PageModel, type Seg } from "../read/index.ts";
import {
  balanced,
  laidOf,
  layoutsIn,
  MOST_LINES,
  PRINT_PAD,
  wide,
  type PrintedLayout,
} from "./printed.ts";

/** A box over this share of the page is its frame, not a room. */
const FRAME = 0.25;
/** A box whose own text covers more than this share of it is a table's cell or a panel of text, not a room. */
const TEXT = 0.25;
/** The most lines a note is wrapped to in a room narrower than a line of MOST_LINES. */
export const ROOM_LINES = 12;
/** A box with this many lines of text above or below what the note marks, across from it, is a column of entries. */
const ENTRIES = 3;
/** How many boxes, each around the one before, are looked through: a name's own box, its room. */
const DEPTH = 3;
/** The step of the search down a room, in points. */
const STEP = 2;
/** Between a note and the lines and marks inside its room, in points. */
const GAP = 3;

const lines = new WeakMap<PageModel, { readonly h: Seg[]; readonly v: Seg[] }>();
function linesOf(page: PageModel): { readonly h: Seg[]; readonly v: Seg[] } {
  const known = lines.get(page);
  if (known !== undefined) return known;
  const found = segmentsOf(page.strokes);
  lines.set(page, found);
  return found;
}

const area = (r: Rect): number => (r.x1 - r.x0) * (r.bottom - r.top);
const overlaps = (a: Rect, b: Rect): boolean =>
  a.x0 < b.x1 - 0.01 && b.x0 < a.x1 - 0.01 && a.top < b.bottom - 0.01 && b.top < a.bottom - 0.01;
const gapOf = (a: Rect, b: Rect): number =>
  Math.hypot(
    Math.max(0, b.x0 - a.x1, a.x0 - b.x1),
    Math.max(0, b.top - a.bottom, a.top - b.bottom),
  );

/** The box ruled on all four sides that `s`, a line lying `flat` or down, is one whole side of, on its `dir` side. */
function boxOn(page: PageModel, s: Seg, flat: boolean, dir: 1 | -1): Rect | null {
  const { h, v } = linesOf(page);
  const near = (a: number, b: number): boolean => Math.abs(a - b) <= SLACK;
  const leg = (at: number): Seg | undefined =>
    (flat ? v : h).find((x) => near(x.at, at) && near(dir === 1 ? x.from : x.to, s.at));
  const [a, b] = [leg(s.from), leg(s.to)];
  if (a === undefined || b === undefined) return null;
  const end = dir === 1 ? a.to : a.from;
  const whole = (flat ? h : v).some(
    (x) => near(x.at, end) && near(x.from, s.from) && near(x.to, s.to),
  );
  if (!whole || !near(end, dir === 1 ? b.to : b.from)) return null;
  const [lo, hi] = [Math.min(s.at, end), Math.max(s.at, end)];
  return flat
    ? { x0: s.from, top: lo, x1: s.to, bottom: hi }
    : { x0: lo, top: s.from, x1: hi, bottom: s.to };
}

/** `r`'s middle lies in `box`. */
const centredIn = (box: Rect, r: Rect): boolean => {
  const [x, y] = [(r.x0 + r.x1) / 2, (r.top + r.bottom) / 2];
  return x > box.x0 && x < box.x1 && y > box.top && y < box.bottom;
};

/** Whether `s` is a side of a tag: a small box with words of its own that are not `r`, as a room's number stands in. */
const tagSide = (page: PageModel, s: Seg, flat: boolean, r: Rect): boolean =>
  ([1, -1] as const).some((dir) => {
    const box = boxOn(page, s, flat, dir);
    return box !== null && !centredIn(box, r) && page.lines.some((l) => centredIn(box, l.rect));
  });

/**
 * The nearest ruled lines past `r` on its four sides, each reaching across all of it; null where a side has none. A
 * tag's side that meets neither line across from it stands inside the box those lines make, and is passed over.
 */
function around(page: PageModel, r: Rect): Rect | null {
  const { h, v } = linesOf(page);
  const down = v.filter((s) => s.from <= r.top + SLACK && s.to >= r.bottom - SLACK);
  const across = h.filter((s) => s.from <= r.x0 + SLACK && s.to >= r.x1 - SLACK);
  const out = {
    x0: down.filter((s) => s.at < r.x0 - SLACK).sort((a, b) => b.at - a.at),
    x1: down.filter((s) => s.at > r.x1 + SLACK).sort((a, b) => a.at - b.at),
    top: across.filter((s) => s.at < r.top - SLACK).sort((a, b) => b.at - a.at),
    bottom: across.filter((s) => s.at > r.bottom + SLACK).sort((a, b) => a.at - b.at),
  };
  for (;;) {
    const [left, right, top, bottom] = [out.x0[0], out.x1[0], out.top[0], out.bottom[0]];
    if (left === undefined || right === undefined || top === undefined || bottom === undefined)
      return null;
    const floats = (s: Seg, lo: Seg, hi: Seg): boolean =>
      s.from > lo.at + SLACK && s.to < hi.at - SLACK;
    if (floats(left, top, bottom) && tagSide(page, left, false, r)) out.x0.shift();
    else if (floats(right, top, bottom) && tagSide(page, right, false, r)) out.x1.shift();
    else if (floats(top, left, right) && tagSide(page, top, true, r)) out.top.shift();
    else if (floats(bottom, left, right) && tagSide(page, bottom, true, r)) out.bottom.shift();
    else return { x0: left.at, top: top.at, x1: right.at, bottom: bottom.at };
  }
}

/**
 * No ruled line inside `box` runs from one of its sides to the other: a name's own box may float in a room and a
 * stair's walking line meet one wall, but a line from wall to wall, as a table's rows and columns draw, parts it.
 */
function bare(page: PageModel, box: Rect): boolean {
  const { h, v } = linesOf(page);
  const within = (at: number, lo: number, hi: number): boolean =>
    at > lo + SLACK && at < hi - SLACK;
  const parts = (s: Seg, lo: number, hi: number): boolean =>
    s.from <= lo + SLACK && s.to >= hi - SLACK;
  // A line that only touches a side from outside, as a wall that ends at the room's, is not inside it.
  const across = h.filter(
    (s) => within(s.at, box.top, box.bottom) && s.to > box.x0 + SLACK && s.from < box.x1 - SLACK,
  );
  const down = v.filter(
    (s) => within(s.at, box.x0, box.x1) && s.to > box.top + SLACK && s.from < box.bottom - SLACK,
  );
  return (
    !across.some((s) => parts(s, box.x0, box.x1)) &&
    !down.some((s) => parts(s, box.top, box.bottom))
  );
}

/** The share of `box` the page's text inside it covers. */
function textShare(page: PageModel, box: Rect): number {
  let covered = 0;
  for (const l of page.lines) {
    const r = l.rect;
    if (r.x0 >= box.x0 && r.x1 <= box.x1 && r.top >= box.top && r.bottom <= box.bottom)
      covered += area(r);
  }
  return covered / area(box);
}

/**
 * Whether `box` holds ENTRIES lines of text or more above or below `target` and across from it: the rows of a table's
 * column whose rules run down its sides but not between its rows. A room holds its name, perhaps a number under it.
 */
function column(page: PageModel, box: Rect, target: Rect): boolean {
  const rows = page.lines.filter(
    (l) =>
      l.rect.top >= box.top &&
      l.rect.bottom <= box.bottom &&
      l.rect.x0 < target.x1 &&
      l.rect.x1 > target.x0 &&
      (l.rect.bottom <= target.top || l.rect.top >= target.bottom),
  );
  return rows.length >= ENTRIES;
}

/**
 * The boxes of ruled lines around `target` that could be its room, nearest first: each around the one before, with no
 * other line inside it, little text, no column of entries, and under FRAME of the page.
 */
export function roomsAround(page: PageModel, target: Rect, pageBox: Rect): Rect[] {
  const out: Rect[] = [];
  let inner = target;
  for (let k = 0; k < DEPTH; k++) {
    const box = around(page, inner);
    if (box === null || area(box) > FRAME * area(pageBox) || !bare(page, box)) break;
    if (column(page, box, target)) break;
    if (textShare(page, box) <= TEXT) out.push(box);
    inner = box;
  }
  return out;
}

/**
 * The layouts of `text` at `size` for a room `width` points across: up to MOST_LINES, else up to ROOM_LINES; none where
 * a word is wider than the room, which a wrap would break inside.
 */
function layoutsFor(font: DrawFont, text: string, size: number, width: number): PrintedLayout[] {
  const out = layoutsIn(font, text, size, width, "red");
  if (out.length > 0) return out;
  const across = width - 2 * PRINT_PAD;
  if (text.split(/\s+/u).some((w) => wide(font, w, size) > across)) return [];
  const lines = balanced(font, text, size, across);
  const fits = lines.length > MOST_LINES && lines.length <= ROOM_LINES;
  const laid = fits ? laidOf(font, lines, size, "red") : null;
  return laid !== null && laid.w <= width ? [laid] : [];
}

export interface RoomPlace {
  readonly box: Rect;
  readonly laid: PrintedLayout;
  /** Points from what it marks. */
  readonly d: number;
  /** Its first line is level with the line it marks, within that line's height. */
  readonly level: boolean;
  /** Under or above the words' line; null where it is beside it. */
  readonly side: RoomSide;
}

/** What a note in a room is about: what it marks, and the words' line, which for a place just after words is theirs. */
export interface RoomAbout {
  readonly target: Rect;
  readonly line: Rect;
}

export type RoomSide = "under" | "above" | null;
export const sideOf = (box: Rect, line: Rect): RoomSide =>
  box.top >= line.bottom - 1 ? "under" : box.bottom <= line.top + 1 ? "above" : null;

/**
 * Whether place `a` is better than `b`: level with its line first, then not over it, as a reader looks for more about
 * a name under it, then nearer, then on fewer lines.
 */
function better(a: RoomPlace, b: RoomPlace | null): boolean {
  if (b === null) return true;
  if (a.level !== b.level) return a.level;
  if ((a.side === "above") !== (b.side === "above")) return b.side === "above";
  if (Math.abs(a.d - b.d) > 0.01) return a.d < b.d;
  return a.laid.lines.length < b.laid.lines.length;
}

/**
 * The note's best free place inside `room` at `size`, GAP inside its lines and clear of `ink`, the page's content and
 * the marks placed already: level with the line it marks where one is free, else the best of the rest (`better`). null
 * where it has none.
 */
export function inRoom(
  room: Rect,
  { target, line }: RoomAbout,
  ink: readonly Rect[],
  font: DrawFont,
  text: string,
  size: number,
): RoomPlace | null {
  const inner = {
    x0: room.x0 + GAP,
    top: room.top + GAP,
    x1: room.x1 - GAP,
    bottom: room.bottom - GAP,
  };
  if (inner.x1 - inner.x0 < 1 || inner.bottom - inner.top < 1) return null;
  // GAP clear of the room's own lines and marks too, so the note reads apart from a name's box.
  const near = ink
    .filter((r) => overlaps(r, inner))
    .map((r) => ({ x0: r.x0 - GAP, top: r.top - GAP, x1: r.x1 + GAP, bottom: r.bottom + GAP }));
  let best: RoomPlace | null = null;
  for (const laid of layoutsFor(font, text, size, inner.x1 - inner.x0)) {
    for (let top = inner.top; top + laid.h <= inner.bottom; top += STEP) {
      const band = near
        .filter((r) => r.top < top + laid.h - 0.01 && r.bottom > top + 0.01)
        .map((r) => [r.x0, r.x1] as const)
        .sort((a, b) => a[0] - b[0]);
      // The free stretches of this band, and in each the place nearest what the note marks.
      let at = inner.x0;
      for (const [a, b] of [...band, [inner.x1, inner.x1] as const]) {
        const [from, to] = [at, Math.min(a, inner.x1)];
        at = Math.max(at, b);
        if (to - from < laid.w) continue;
        const ideal = (target.x0 + target.x1 - laid.w) / 2;
        const x0 = Math.min(Math.max(ideal, from), to - laid.w);
        const box = { x0, top, x1: x0 + laid.w, bottom: top + laid.h };
        const level = Math.abs(top - target.top) <= target.bottom - target.top;
        const place = { box, laid, d: gapOf(box, target), level, side: sideOf(box, line) };
        if (better(place, best)) best = place;
      }
    }
  }
  return best;
}

const same = (a: Rect, b: Rect): boolean =>
  Math.abs(a.x0 - b.x0) <= SLACK &&
  Math.abs(a.x1 - b.x1) <= SLACK &&
  Math.abs(a.top - b.top) <= SLACK &&
  Math.abs(a.bottom - b.bottom) <= SLACK;

/**
 * Whether a note at `box`, beside what one of `rooms` holds, lies inside another box ruled on all four sides, a room,
 * a cell or a title block's panel, with no line inside it from side to side: there it would read as about what that
 * box holds, so the note is refused with the room it has. The box around the note's middle is the one it lies in,
 * though the note reach that box's wall.
 */
export function inAnother(
  page: PageModel,
  box: Rect,
  rooms: readonly Rect[],
  pageBox: Rect,
): boolean {
  const [x, y] = [(box.x0 + box.x1) / 2, (box.top + box.bottom) / 2];
  const other = around(page, { x0: x, top: y, x1: x, bottom: y });
  return (
    other !== null &&
    area(other) <= FRAME * area(pageBox) &&
    bare(page, other) &&
    !rooms.some((r) => same(r, other))
  );
}
