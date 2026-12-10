// Where a stamp's text goes on each of its pages, as the page is shown. It keeps the room a printed note keeps: a
// quarter inch from the page's edge and 6 pt from the page's own text and drawings. At an edge it moves in from that
// edge, up to an inch from it, as little as keeps the room, and to the same place on every page of the stamp, so a run
// of numbers sits in one place; where no such place keeps the room on a page, it keeps the place the most pages share,
// and its fault names how near it is and the nearest place that keeps both.
import type { StampFault } from "@agentic-office/contracts";
import type { PageKey, Rect, StampAt } from "@agentic-office/types";
import type { ObjectDoc } from "../objects/index.ts";
import { textWidth } from "../fill/fonts.ts";
import type { PageModel, PdfModel } from "../read/index.ts";
import { bounds, drawnNote, gapTo, nearMark } from "../notes/place.ts";
import { CLEAR, edgesOf, ownContent, printedFont, PRINT_EDGE } from "../notes/printed.ts";
import { partsOf } from "./read.ts";

/** How far in from its quarter inch a stamp at an edge may move: to an inch from the edge. */
const MOVE = 54;

export interface StampPlaced {
  readonly page: PageModel;
  readonly text: string;
  /** In display space, the text's box: its advance across, its ascent and descent down. */
  readonly box: Rect;
  /** Display points from the box's left end to its baseline. */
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

/** The box of a text `w` wide and `h` high at `at`, moved `d` points in from its edge. */
function boxAt(area: Rect, at: StampAt, w: number, h: number, d: number): Rect {
  const { row, col } = partsOf(at);
  const sideways = row === "middle" ? d : 0;
  const x0 =
    col === "left"
      ? PRINT_EDGE + sideways
      : col === "right"
        ? area.x1 - PRINT_EDGE - sideways - w
        : (area.x1 - w) / 2;
  const down = row === "middle" ? 0 : d;
  const top =
    row === "top"
      ? PRINT_EDGE + down
      : row === "bottom"
        ? area.bottom - PRINT_EDGE - down - h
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
  return r.edge >= PRINT_EDGE - 0.01 && r.clear >= CLEAR - 0.01;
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
  const near = nearMark(model, page, box, size, [...halos, ...edgesOf(page)], reach);
  if (near === null) return null;
  return { right: near.place.box.x0 - box.x0, down: near.place.box.top - box.top };
}

export interface StampInput {
  readonly pages: readonly PageKey[];
  readonly texts: readonly string[];
  readonly at: StampAt;
  readonly size: number;
}

/**
 * Each page's place for the stamp: moved in from its edge by the least distance that keeps the room on every page,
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
    return [{ page, text, w, room }];
  });
  const moves = partsOf(s.at).col === "centre" && partsOf(s.at).row === "middle" ? [0] : steps();
  const kept = (d: number): number =>
    laid.filter((l) => keeps(l.room, boxAt(l.room.area, s.at, l.w, ascent + descent, d))).length;
  const counts = moves.map(kept);
  const most = Math.max(...counts);
  const d = most === 0 ? 0 : (moves[counts.indexOf(most)] ?? 0);
  return laid.map((l) => {
    const box = boxAt(l.room.area, s.at, l.w, ascent + descent, d);
    const r = roomOfBox(l.room, box);
    const short = {
      edge: r.edge < PRINT_EDGE - 0.5 ? r.edge : null,
      clear: r.clear < CLEAR - 0.5 ? r.clear : null,
    };
    const fault =
      short.edge === null && short.clear === null
        ? null
        : { ...short, free: freeOf(model, l.page, l.room, box) };
    return { page: l.page, text: l.text, box, base: ascent, fault };
  });
}

const steps = (): number[] => Array.from({ length: MOVE + 1 }, (_, k) => k);

/** How far a stamp was moved in from its quarter inch: the same on each of its pages. */
export function insetOf(placed: readonly StampPlaced[], at: StampAt): number {
  const first = placed[0];
  if (first === undefined) return 0;
  const area = bounds(first.page);
  const b = first.box;
  const { row, col } = partsOf(at);
  if (row === "top") return b.top - PRINT_EDGE;
  if (row === "bottom") return area.bottom - PRINT_EDGE - b.bottom;
  if (col === "left") return b.x0 - PRINT_EDGE;
  return col === "right" ? area.x1 - PRINT_EDGE - b.x1 : 0;
}
