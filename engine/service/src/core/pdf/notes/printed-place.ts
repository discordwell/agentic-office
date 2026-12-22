// Where a save's printed notes go. Each sits level with the line it marks, its first line on that line's baseline, in
// the free span of that line nearest what it marks: a gap between its words, a table's cell, or a margin. A page's
// notes take one margin, the one with more room: a note an earlier one keeps from its line there goes below that note,
// still beside its line or a later one of its paragraph, and takes the other margin only where it has no place in this
// one. Where its text does not fit there it wraps to more lines and is set smaller, down to LEAST_SIZE, and only then
// shifts up or down within that span, never further than a line's height. Where its lines meet what lies over or under
// the span's end beside what it marks, it goes further along the span, to the nearest place free at its own height, if
// no margin holds it on as few lines. A label for a black box goes inside it, in
// white, where the box holds it and no other note; a note about what a room of ruled lines holds, as a drawing's room
// holds its name, goes inside that room where it has room (printed-room.ts), else beside its line as any note, at the
// best place there that lies inside no other room, so a shorter text or a smaller size never loses the place a longer
// or larger one takes. A page keeps one size of printed note: a
// note on a page that holds ao's printed notes takes their size where it fits at it; the save's other notes share one
// size, the largest at which each still takes the best place it has at any size. A note with no place beside its lines
// is refused with the room there is: never put further off, never an icon. Each keeps PRINT_EDGE from the page's edge
// and CLEAR from the page's own text and drawings, its stamps, the answers ao wrote into it and its notes, though a
// label may touch the box it labels; it crosses no ruled line. Display space.
import type { PageKey, Rect } from "@agentic-office/types";
import type { DrawFont } from "../fill/fonts.ts";
import type { ObjectDoc } from "../objects/index.ts";
import type { PageModel, PdfModel, TextLine } from "../read/index.ts";
import { freeAcross } from "./across.ts";
import { othersBeside, rowsOf, type Row } from "./level.ts";
import { bounds, contentOn, drawnNote, FOOT } from "./place.ts";
import { inAnother, inRoom, roomsAround } from "./printed-room.ts";
import {
  baseOf,
  CLEAR,
  edgesOf,
  heightOf,
  layoutsIn,
  MOST_LINES,
  ownContent,
  PRINT_PAD,
  printedFont,
  SIZES,
  type PrintedLayout,
} from "./printed.ts";

/** A printed note a save writes: what it marks, on which page, its text, and whether it labels a black box. */
export interface PrintAsk {
  readonly page: PageModel;
  readonly target: Rect;
  /** The line whose room of ruled lines is the note's, the words' for a place just after them; none, what it marks. */
  readonly line?: Rect;
  readonly text: string;
  readonly box: boolean;
  /** The words it marks, a box a line: each of their lines is the note's own row. */
  readonly words?: readonly Rect[];
}

export interface PrintPlace {
  /** The text's box, its /Rect. */
  readonly box: Rect;
  readonly laid: PrintedLayout;
  /**
   * In a gap of its line, in a margin of the page, inside the black box it labels, or inside the room of ruled lines
   * that holds what it marks (printed-room.ts).
   */
  readonly where: "beside" | "margin" | "in_box" | "in_room";
  /** Points its first line sits below the baseline of the line it marks, above when negative. */
  readonly shift: number;
  /** A label beside its black box, which holds another note. */
  readonly held: boolean;
  /** Beside what it marks outside the room of ruled lines that holds that, which has no place for it. */
  readonly outside: boolean;
  /** Outside that room: about how many characters of its text would fit in it at the least size; else null. */
  readonly holds: number | null;
  /**
   * Where it runs down beside rows other than its own, how far down its page, in percent, its whole text stands beside
   * no row (printed-plan.ts); null where no height of the page has that.
   */
  readonly clearAt?: number | null;
}
/**
 * A note with no place on its line, or none in the room of ruled lines that holds what it marks nor beside it outside
 * another such box (`room`): about `fits` characters of its `of` would fit at the least size.
 */
export interface PrintRefused {
  readonly fits: number;
  readonly of: number;
  readonly room: boolean;
}

/** Between what a note marks and its text, where the span leaves the room. */
export const GAP = 3;
/** A box's text keeps this far inside it. */
const INSET = 2;
/** Beyond a line's height from its line, the most a note of five lines at the largest size reaches, and its halo. */
const REACH = 60;
/** The least share of the page's text width a paragraph's lines run across to be prose. */
const PROSE = 0.4;

interface Line {
  /** Its baseline; null where no line of text is level with what the note marks. */
  readonly base: number | null;
  readonly top: number;
  readonly bottom: number;
  /** The most a note shifts from it: its height as set. */
  readonly pitch: number;
  /** The paragraph it is a line of, whose other lines a note may run beside. */
  readonly own: Rect | null;
  readonly text: string;
}

const overlap = (a: Rect, top: number, bottom: number): number =>
  Math.min(a.bottom, bottom) - Math.max(a.top, top);

/**
 * The page's line level with the top of what a note marks, the one most within its first band; and, where that is a
 * line of a paragraph of prose, the paragraph's lines below it, beside which a note may start under an earlier one.
 */
function lineOf(page: PageModel, target: Rect): { readonly line: Line; readonly below: Line[] } {
  const bottom = Math.min(target.bottom, target.top + FOOT);
  const line = page.lines
    .filter((l) => l.dir === 0 && !l.invisible && overlap(l.rect, target.top, bottom) > 0)
    .sort((a, b) => overlap(b.rect, target.top, bottom) - overlap(a.rect, target.top, bottom))[0];
  if (line === undefined)
    return {
      line: { base: null, top: target.top, bottom, pitch: 12, own: null, text: "" },
      below: [],
    };
  const k = page.lines.indexOf(line);
  // A paragraph of prose: lines across at least PROSE of the page's text, not a table's column read as one.
  const across = (r: Rect): number => r.x1 - r.x0;
  const text = page.lines.map((l) => l.rect);
  const width = Math.max(...text.map((r) => r.x1)) - Math.min(...text.map((r) => r.x0));
  const block = page.blocks.find(
    (b) =>
      (b.kind === "paragraph" || b.kind === "list_item") &&
      b.lines.length > 1 &&
      b.lines.includes(k) &&
      across(b.rect) >= PROSE * width,
  );
  const own = block?.rect ?? null;
  const of = (l: TextLine): Line => ({
    base: l.base,
    top: l.rect.top,
    bottom: l.rect.bottom,
    pitch: Math.max(...l.spans.map((s) => s.size)) * 1.2,
    own,
    text: l.text.trim(),
  });
  const below = (block?.lines ?? [])
    .flatMap((i) => page.lines[i] ?? [])
    .filter(
      (l) => l.dir === 0 && !l.invisible && (l.rect.top + l.rect.bottom) / 2 > line.rect.bottom,
    )
    .sort((a, b) => a.rect.top - b.rect.top);
  return { line: of(line), below: below.map(of) };
}

/** A sentence that ends within a line, "in May. The", its last word no short form's as "St. Anne" or "No. 4" is. */
const ENDS_WITHIN = /(?:^|\s)[\p{Ll}\d][\p{Ll}\d,'’-]*[.!?]["'’”)]?\s+["'‘“(]?\p{Lu}/u;

/**
 * The lines of prose that carry on the sentence of the line level with what a note marks, which are the note's row
 * too: each below a line with no stop at its end, and itself starting in lower case or holding the sentence's end. A
 * list's rows, each ending in a figure and starting a new item, carry on none.
 */
function carriedOn(page: PageModel, target: PrintAsk["target"]): PrintAsk["target"][] {
  const { line, below } = lineOf(page, target);
  const out: PrintAsk["target"][] = [];
  for (const [k, l] of below.entries()) {
    const above = k === 0 ? line : below[k - 1];
    const on =
      /^\p{Ll}/u.test(l.text) || /[.!?]["')]?$/u.test(l.text) || ENDS_WITHIN.test(l.text);
    if (above === undefined || /[.!?;:]["')]?$/u.test(above.text) || !on) break;
    out.push({ x0: 0, top: l.top, x1: 0, bottom: l.bottom });
  }
  return out;
}

/** The rows that are a note's own: the lines of the words it marks, and those that carry on their sentence. */
export const ownRows = ({
  page,
  target,
  words = [],
}: Pick<PrintAsk, "page" | "target" | "words">): PrintAsk["target"][] => [
  ...words,
  ...[target, ...words.slice(1).slice(-1)].flatMap((r) => carriedOn(page, r)),
];

type Side = "left" | "right";
/** A free stretch across the line's band, how far it lies from what the note marks, and its margin, if it is one. */
interface Span {
  readonly x0: number;
  readonly x1: number;
  readonly d: number;
  readonly margin: Side | null;
}

interface Room {
  readonly ask: PrintAsk;
  readonly line: Line;
  /** Its paragraph's lines below it, top down. */
  readonly below: readonly Line[];
  readonly ink: readonly Rect[];
  /** The notes the page keeps and the marks the save placed there: a black box one of them is on holds no label. */
  readonly marks: readonly Rect[];
  readonly spans: readonly Span[];
  readonly sides: Sides;
  /** The page's margin with more room, which its notes take before the other. */
  readonly side: Side;
  readonly rows: readonly Row[];
  readonly font: DrawFont;
  /** The boxes of ruled lines around what it marks that could be its room, nearest first. */
  readonly rooms: readonly Rect[];
}

/** Overlapping by more than a hundredth of a point: a box that fills its span exactly only touches its ends. */
const overlaps = (a: Rect, b: Rect): boolean =>
  a.x0 < b.x1 - 0.01 && b.x0 < a.x1 - 0.01 && a.top < b.bottom - 0.01 && b.top < a.bottom - 0.01;
const within = (r: Rect, box: Rect): boolean =>
  r.x0 >= box.x0 - 0.5 &&
  r.x1 <= box.x1 + 0.5 &&
  r.top >= box.top - 0.5 &&
  r.bottom <= box.bottom + 0.5;
const grown = (r: Rect, by: number): Rect => ({
  x0: r.x0 - by,
  top: r.top - by,
  x1: r.x1 + by,
  bottom: r.bottom + by,
});

/** Where the page's content starts and ends across it, what the note marks included. */
interface Sides {
  readonly left: number;
  readonly right: number;
}
function sidesOf(model: PdfModel, ask: PrintAsk): Sides {
  const all = contentOn(model, ask.page);
  return {
    left: Math.min(...all.map((r) => r.x0), ask.target.x0),
    right: Math.max(...all.map((r) => r.x1), ask.target.x1),
  };
}

/** The page's margin with more room beside its content, the right one where the two are as wide. */
function wideSide(page: PageModel, { left, right }: Sides): Side {
  const area = bounds(page);
  return area.x1 - right >= left - area.x0 - 0.5 ? "right" : "left";
}

/** The free stretches of the line's band, nearest what the note marks first, the side after it first among equals. */
function spansOf(ask: PrintAsk, line: Line, ink: readonly Rect[], sides: Sides): Span[] {
  const { left, right } = sides;
  const t = ask.target;
  const spans = freeAcross(ink, { ...bounds(ask.page), top: line.top, bottom: line.bottom })
    .map(([x0, x1]): Span => ({
      x0,
      x1,
      d: x1 <= t.x0 ? t.x0 - x1 : x0 >= t.x1 ? x0 - t.x1 : 0,
      // Within a stroke's width of the content's sides: a table's border is drawn half outside its rule.
      margin: x0 >= right - 1 ? "right" : x1 <= left + 1 ? "left" : null,
    }))
    .filter((s) => s.x1 - s.x0 >= 1);
  return spans.sort((a, b) => a.d - b.d || b.x0 - a.x0);
}

/**
 * The room a note keeps off `r`: CLEAR all round, but not past a ruled line that bounds r, one across its width above
 * or below it, as a table's rows lie, or one down its height either side, as a row's cells lie. The rule keeps the room
 * beyond it, so a note in the next cell or row keeps no more than off r itself; one in r's own cell keeps CLEAR.
 */
function halo(r: Rect, strokes: readonly Rect[]): Rect {
  let { x0, top, x1, bottom } = grown(r, CLEAR);
  for (const s of strokes) {
    const across = s.x0 <= r.x0 + 1 && s.x1 >= r.x1 - 1;
    const down = s.top <= r.top + 1 && s.bottom >= r.bottom - 1;
    if (across && s.bottom <= r.top + 0.5) top = Math.max(top, s.bottom);
    if (across && s.top >= r.bottom - 0.5) bottom = Math.min(bottom, s.top);
    if (down && s.x1 <= r.x0 + 0.5) x0 = Math.max(x0, s.x1);
    if (down && s.x0 >= r.x1 - 0.5) x1 = Math.min(x1, s.x0);
  }
  return { x0, top, x1, bottom };
}

/**
 * What a printed note keeps clear of on its page: the page's own content, its stamps, the answers ao wrote into it and
 * the notes it keeps, each grown by CLEAR up to the ruled lines that bound it (halo), but the black box it labels and
 * what that box covers, which its label may touch; the ruled lines, which it only never crosses; what it marks; the
 * page's edges; and `taken`, the marks the save already placed there, CLEAR apart across a line, so two notes side by
 * side read as two, though notes on neighbouring lines may sit closer.
 */
function roomOf(model: PdfModel, doc: ObjectDoc, ask: PrintAsk, taken: readonly Rect[]): Room {
  const { page, target } = ask;
  const { line, below } = lineOf(page, target);
  const last = below.at(-1) ?? line;
  const rooms = ask.box ? [] : roomsAround(page, ask.line ?? target, bounds(page));
  // Only what a note within a line's height of its lines, or in a room around what it marks, could meet: a dense page
  // draws thousands of runs.
  const near = (r: Rect): boolean =>
    (r.bottom > line.top - line.pitch - REACH && r.top < last.bottom + last.pitch + REACH) ||
    rooms.some((room) => overlaps(r, room));
  const own = ownContent(model, page).filter((r) => near(r) && !(ask.box && within(r, target)));
  const strokes = page.strokes.filter(near);
  // A printed note draws its text in its box; a sticky note's icon takes the square PDFKit draws.
  const notes = model.notes
    .filter((n) => n.page === page.key)
    .map((n) => (n.kind === "free_text" ? n.rect : drawnNote(n.rect)))
    .filter(near);
  const ink = [
    ...[...own, ...notes].map((r) => halo(r, strokes)),
    ...strokes,
    target,
    ...edgesOf(page),
    ...taken.map((r) => ({ ...r, x0: r.x0 - CLEAR, x1: r.x1 + CLEAR })),
  ];
  const sides = sidesOf(model, ask);
  return {
    ask,
    line,
    below,
    ink,
    marks: [...notes, ...taken],
    spans: spansOf(ask, line, ink, sides),
    sides,
    side: wideSide(page, sides),
    rows: rowsOf(page),
    font: printedFont(doc),
    rooms,
  };
}

/**
 * How well a place keeps to what it marks, better first: not outside the room that holds that; then running beside the
 * fewest other rows, as a box beside a table's row that runs down beside the rows under it reads as about them too;
 * then starting beside the line it marks rather than a later line of its paragraph (`down`, how many lines later); then
 * the nearer span, by its own distance; then on the line's baseline rather than shifted. The save's size keeps each
 * note's best of these (`classWorse`), to which two places further along one span are as near, so that a size a few
 * points nearer sets no save smaller; among places of one size, the nearer and then the fewer lines win.
 */
interface Rank {
  readonly outside: boolean;
  readonly d: number;
  readonly shifted: boolean;
  readonly beside: number;
  readonly lines: number;
  readonly down: number;
  /** The span it lies further along than right beside what it marks (`alongSpan`). */
  readonly along?: number;
}
const rowsWorse = (a: Rank, b: Rank): number =>
  Number(a.outside) - Number(b.outside) || a.beside - b.beside || a.down - b.down;
const classWorse = (a: Rank, b: Rank): number =>
  rowsWorse(a, b) ||
  (a.along !== undefined && a.along === b.along ? 0 : a.d - b.d) ||
  Number(a.shifted) - Number(b.shifted);
const worse = (a: Rank, b: Rank): number =>
  rowsWorse(a, b) || a.d - b.d || Number(a.shifted) - Number(b.shifted) || a.lines - b.lines;
/**
 * Between two places in one margin, as where the page's notes part it, the one that holds the note on fewer lines, the
 * nearer among equals. The line's gaps nearer what it marks still come first.
 */
const marginWorse = (a: Rank, b: Rank): number =>
  a.beside - b.beside || Number(a.shifted) - Number(b.shifted) || a.lines - b.lines || a.d - b.d;

/** The rows a box runs beside other than those of the words it marks, and but its paragraph's from a margin. */
function besideOf(room: Room, box: Rect): number {
  const own = room.line.own;
  const outside = own !== null && (box.x1 <= own.x0 || box.x0 >= own.x1);
  const mine = [...(room.ask.words ?? []), ...(own !== null && outside ? [own] : [])];
  return othersBeside(room.rows, room.ask.target, box).filter(
    (r) => !mine.some((m) => r.mid >= m.top && r.mid <= m.bottom),
  ).length;
}

/** A black box holds one label: a note on it, of the page's or of the save's, keeps out another. */
const boxHeld = (room: Room): boolean =>
  room.ask.box && room.marks.some((m) => overlaps(m, room.ask.target));

/** Inside the black box the note labels, in white, centred, where the box holds it at `size` and holds no other note. */
function inBox(room: Room, size: number): PrintPlace | null {
  const t = room.ask.target;
  if (boxHeld(room)) return null;
  // The label's own box leaves PRINT_PAD round its text, inside the INSET its text keeps from the black box's edge.
  const inner = 2 * (INSET - PRINT_PAD);
  const laid = layoutsIn(room.font, room.ask.text, size, t.x1 - t.x0 - inner, "white").find(
    (l) => l.h <= t.bottom - t.top - inner,
  );
  if (laid === undefined) return null;
  const x0 = (t.x0 + t.x1 - laid.w) / 2;
  const top = (t.top + t.bottom - laid.h) / 2;
  return {
    box: { x0, top, x1: x0 + laid.w, bottom: top + laid.h },
    laid,
    where: "in_box",
    shift: 0,
    held: false,
    outside: false,
    holds: null,
  };
}

/** The top that sets a note's first line at `size` on the line's baseline, or its middle level with the band's. */
const levelTop = (line: Line, size: number): number =>
  (line.base ?? (line.top + line.bottom) / 2 + size * 0.35) - baseOf(size);

/**
 * The shifts of a box `h` high from the level top `at`, the least first: whole points to the line's height, and the
 * shifts that set it just under or just over what lies across the span, which a whole point can miss in a tight row.
 */
function shifts(room: Room, s: Span, at: number, h: number, ink = room.ink): number[] {
  const across = ink.filter((r) => r.x0 < s.x1 && r.x1 > s.x0);
  const flush = across.flatMap((r) => [r.bottom + 0.02 - at, r.top - 0.02 - h - at]);
  const whole = Array.from(
    { length: 2 * Math.floor(room.line.pitch) + 1 },
    (_, k) => k - Math.floor(room.line.pitch),
  );
  return [...whole, ...flush]
    .filter((d) => Math.abs(d) <= room.line.pitch)
    .sort((a, b) => Math.abs(a) - Math.abs(b) || a - b);
}

type Found = { readonly place: PrintPlace; readonly rank: Rank };

/** Where a layout is tried: its left, how far it is shifted from its line's level, and how far off that counts. */
interface Spot {
  readonly x0: number;
  readonly shift: number;
  readonly d: number;
}

/** `laid` at a free spot of span `s`, with how well that keeps to what it marks; null where it lies in another room. */
function foundAt(room: Room, s: Span, laid: PrintedLayout, { x0, shift, d }: Spot): Found | null {
  const top = levelTop(room.line, laid.size) + shift;
  const box = { x0, top, x1: x0 + laid.w, bottom: top + laid.h };
  // Outside the room that holds what it marks, a place inside another room reads as about what that room holds.
  if (room.rooms.length > 0 && inAnother(room.ask.page, box, room.rooms, bounds(room.ask.page)))
    return null;
  const shifted = Math.abs(shift) > 0.01;
  const lines = laid.lines.length;
  return {
    place: {
      box,
      laid,
      where: s.margin === null ? "beside" : "margin",
      shift: Math.round(shift * 10) / 10,
      held: boxHeld(room),
      outside: false,
      holds: null,
    },
    rank: { outside: false, d, shifted, beside: besideOf(room, box), lines, down: 0 },
  };
}

/** The left of a box `w` wide at the end of a free stretch nearest what the note marks, GAP off where it has room. */
function leftIn([x0, x1]: readonly [number, number], w: number, after: boolean): number {
  const gap = Math.min(GAP, x1 - x0 - w);
  return after ? x0 + gap : x1 - gap - w;
}

/** Whether a box from `top` to `bottom` is still level with its line. */
const levelWith = (line: Line, top: number, bottom: number): boolean =>
  top < line.bottom && bottom > line.top;

const bestOf = (found: readonly (Found | null)[]): Found | null =>
  found.reduce((b, x) => (x !== null && (b === null || worse(x.rank, b.rank) < 0) ? x : b), null);

/**
 * The best place in span `k` at `size`: each layout at the least shift that frees it, on the baseline best, a shifted
 * box still level with the line; then the fewest rows beside, the fewest lines.
 */
function inSpan(room: Room, k: number, size: number): Found | null {
  const s = room.spans[k];
  if (s === undefined) return null;
  const after = s.x0 >= room.ask.target.x1;
  const at = levelTop(room.line, size);
  const layouts = layoutsIn(room.font, room.ask.text, size, s.x1 - s.x0, "red");
  return bestOf(
    layouts.map((laid) => {
      const x0 = leftIn([s.x0, s.x1], laid.w, after);
      const shift = shifts(room, s, at, laid.h).find((d) => {
        const box = { x0, top: at + d, x1: x0 + laid.w, bottom: at + d + laid.h };
        return levelWith(room.line, box.top, box.bottom) && !room.ink.some((r) => overlaps(r, box));
      });
      return shift === undefined ? null : foundAt(room, s, laid, { x0, shift, d: s.d });
    }),
  );
}

/**
 * The best place at `size` further along span `k`, for a text whose lines have no room right beside what it marks: two
 * lines after a key's words meet the picture under it, and past the picture they are free. For each number of lines it
 * is the nearest stretch free at that height that holds the text on no more, at the least shift that has one. The
 * margin's part of a span is none of it: `under` searches that.
 */
function alongSpan(room: Room, k: number, size: number): Found | null {
  const s = room.spans[k];
  if (s === undefined || s.margin !== null) return null;
  const { target, text } = room.ask;
  const after = s.x0 >= target.x1;
  const at = levelTop(room.line, size);
  const known = new Map<number, readonly PrintedLayout[]>();
  const layouts = (width: number): readonly PrintedLayout[] => {
    const laid = known.get(width) ?? layoutsIn(room.font, text, size, width, "red");
    known.set(width, laid);
    return laid;
  };
  // Most of a dense page's gaps hold no word of the note, and none holds it on fewer lines than the whole span would.
  const fewest = layouts(s.x1 - s.x0)[0]?.lines.length;
  if (fewest === undefined) return null;
  const [lo, hi] = [at - room.line.pitch, at + room.line.pitch + heightOf(size, MOST_LINES)];
  const ink = room.ink.filter((r) => r.x0 < s.x1 && r.x1 > s.x0 && r.bottom > lo && r.top < hi);
  const inMargin = (x0: number, w: number): boolean =>
    after ? x0 >= room.sides.right - 1 : x0 + w <= room.sides.left + 1;
  const onLines = (n: number): Found | null => {
    const h = heightOf(size, n);
    for (const shift of new Set(shifts(room, s, at, h, ink))) {
      const [top, bottom] = [at + shift, at + shift + h];
      if (!levelWith(room.line, top, bottom)) continue;
      const free = freeAcross(ink, { x0: s.x0, top, x1: s.x1, bottom });
      for (const f of after ? free : free.reverse()) {
        const laid = layouts(f[1] - f[0]).find((l) => l.lines.length <= n);
        if (laid === undefined || inMargin(leftIn(f, laid.w, after), laid.w)) continue;
        const d = after ? f[0] - target.x1 : target.x0 - f[1];
        const found = foundAt(room, s, laid, { x0: leftIn(f, laid.w, after), shift, d });
        if (found !== null) return { ...found, rank: { ...found.rank, along: k } };
      }
    }
    return null;
  };
  return bestOf(Array.from({ length: MOST_LINES + 1 - fewest }, (_, i) => onLines(fewest + i)));
}

/**
 * The parts of free stretches in margin `side`: CLEAR beyond the page's content, as its widest line's halo leaves it
 * (the content's sides take a point more than the text, as spansOf reads a margin).
 */
function marginParts(room: Room, spans: readonly Span[], side: Side): Span[] {
  const t = room.ask.target;
  return spans.flatMap((s) => {
    const x0 = side === "right" ? Math.max(s.x0, room.sides.right - 1 + CLEAR) : s.x0;
    const x1 = side === "left" ? Math.min(s.x1, room.sides.left + 1 - CLEAR) : s.x1;
    const d = side === "right" ? x0 - t.x1 : t.x0 - x1;
    return x1 - x0 >= 1 ? [{ x0, x1, d: Math.max(0, d), margin: side }] : [];
  });
}

/**
 * The note's best place in margin `side` at `size` below an earlier note that holds it there, starting beside its own
 * line or the first of its paragraph's later lines that has one. It keeps CLEAR from the save's notes too, so the two
 * read apart. A line's margin is free where it is free at the line's foot, the lowest a box may start and still be
 * level with it, and the margin of a short last line is the page's, not the gap after its words.
 */
function under(room: Room, side: Side, size: number): Found | undefined {
  const ink = [...room.ink, ...room.marks.map((m) => grown(m, CLEAR))];
  for (const [down, line] of [room.line, ...room.below].entries()) {
    const foot = { ...line, top: line.bottom - 0.5 };
    const spans = marginParts(room, spansOf(room.ask, foot, ink, room.sides), side);
    const at = { ...room, line, spans, ink };
    const found = spans
      .flatMap((_, k) => inSpan(at, k, size) ?? [])
      .sort((a, b) => marginWorse(a.rank, b.rank))[0];
    if (found !== undefined) return { ...found, rank: { ...found.rank, down } };
  }
  return undefined;
}

/**
 * The note's best place at `size` and how well it keeps to what it marks; null when its line has none. A label goes
 * inside its black box, a note about what a room holds inside the room; else beside its line (besideLine), outside
 * that room but in no other (inSpan).
 */
function placeAt(room: Room, size: number): Found | null {
  if (room.ask.box) {
    const place = inBox(room, size);
    const rank = {
      outside: false,
      d: -1,
      shifted: false,
      beside: 0,
      lines: place?.laid.lines.length ?? 0,
      down: 0,
    };
    if (place !== null) return { place, rank };
  }
  const inside = insideRoom(room, size);
  if (inside !== null) return inside;
  const found = besideLine(room, size);
  if (found === null || room.rooms.length === 0) return found;
  return {
    place: { ...found.place, outside: true },
    rank: { ...found.rank, outside: true },
  };
}

/** The note's best place at `size` in the nearest room of ruled lines around what it marks that has one. */
function insideRoom(room: Room, size: number): Found | null {
  const about = { target: room.ask.target, line: room.ask.line ?? room.ask.target };
  for (const r of room.rooms) {
    const p = inRoom(r, about, room.ink, room.font, room.ask.text, size);
    if (p === null) continue;
    const lines = p.laid.lines.length;
    const as = { where: "in_room", shift: 0, held: false, outside: false, holds: null } as const;
    const rank = { outside: false, d: p.d, shifted: false, beside: 0, lines, down: 0 };
    return { place: { box: p.box, laid: p.laid, ...as }, rank };
  }
  return null;
}

/**
 * The note's best place beside its line at `size`: right beside what it marks or in a margin (`atSides`); further along
 * its line (`alongSpan`) where it has neither, or only a margin that takes it on more lines, as one a few words wide
 * does. That place then ranks as the margin's, so it moves no other note to another size.
 */
function besideLine(room: Room, size: number): Found | null {
  const found = atSides(room, size);
  if (found !== null && found.place.where !== "margin") return found;
  const along = bestOf(room.spans.map((_, k) => alongSpan(room, k, size)));
  if (found === null || along === null) return found ?? along;
  const fewer = along.rank.lines < found.rank.lines && along.rank.beside <= found.rank.beside;
  return fewer ? { place: along.place, rank: found.rank } : found;
}

/**
 * The note's best place right beside what it marks, in a gap of its line, or in a margin. Of the two margins it takes
 * the page's wider one, level with its line or else below an earlier note there (`under`), and the other only where it
 * has no place in that one.
 */
function atSides(room: Room, size: number): Found | null {
  let best: Found | null = null;
  const margins = new Map<Side, Found>();
  for (const [k, s] of room.spans.entries()) {
    const found = inSpan(room, k, size);
    if (found === null) continue;
    if (s.margin === null) {
      if (best === null || worse(found.rank, best.rank) < 0) best = found;
      continue;
    }
    const held = margins.get(s.margin);
    if (held === undefined || marginWorse(found.rank, held.rank) < 0) margins.set(s.margin, found);
  }
  const other = room.side === "left" ? "right" : "left";
  const margin =
    margins.get(room.side) ??
    under(room, room.side, size) ??
    margins.get(other) ??
    under(room, other, size);
  return margin !== undefined && (best === null || worse(margin.rank, best.rank) < 0)
    ? margin
    : best;
}

/** How many characters of the note's text, from its start and by whole words, have a place, `at`, at the least size. */
function fitting(room: Room, at: (room: Room, size: number) => Found | null): number {
  const words = room.ask.text.split(/\s+/u);
  const least = SIZES.at(-1) ?? 6;
  let [lo, hi] = [0, words.length];
  while (lo < hi) {
    const mid = Math.ceil((lo + hi) / 2);
    const text = words.slice(0, mid).join(" ");
    if (at({ ...room, ask: { ...room.ask, text } }, least) === null) hi = mid - 1;
    else lo = mid;
  }
  return words.slice(0, lo).join(" ").length;
}

/**
 * At the largest size up to `most` at which the note has a place, one outside its room only where the room has none at
 * any size; null where it has none even at the least.
 */
function atMost(room: Room, most: number): PrintPlace | null {
  let outside: PrintPlace | null = null;
  for (const size of SIZES.filter((s) => s <= most + 0.01)) {
    const place = placeAt(room, size)?.place;
    if (place?.outside === false) return place;
    outside ??= place ?? null;
  }
  return outside;
}

/** One more note's place, at the largest size up to `most` that has one, clear of `taken`; null where none has. */
export const placeAfter = (
  model: PdfModel,
  doc: ObjectDoc,
  ask: PrintAsk,
  taken: readonly Rect[],
  most: number,
): PrintPlace | null => atMost(roomOf(model, doc, ask, taken), most);

/**
 * The save's printed notes placed, each in turn clear of those before it on its page. A note on a page whose printed
 * notes of ao's the save keeps have a size, `kept`, takes that size where it has a place at it, and a smaller one only
 * where it has none. The others share one size: the largest at which each of them takes a place as good as its best at
 * any size, and none leaves its room for an earlier note there where a smaller size holds both. A note with no place at
 * the least size is refused. `asks` in the order they are placed.
 */
export function placeSave(
  model: PdfModel,
  doc: ObjectDoc,
  asks: readonly PrintAsk[],
  kept: ReadonlyMap<PageKey, number> = new Map(),
): { readonly placed: readonly (PrintPlace | PrintRefused)[] } {
  const ranks = asks.map((ask) => {
    if (kept.has(ask.page.key)) return [];
    const room = roomOf(model, doc, ask, []);
    return SIZES.map((size) => placeAt(room, size)?.rank ?? null);
  });
  const best = ranks.map((r) =>
    r.reduce<Rank | null>(
      (b, x) => (x !== null && (b === null || classWorse(x, b) < 0) ? x : b),
      null,
    ),
  );
  const fit = SIZES.findIndex((_, i) =>
    ranks.every((r, n) => {
      const b = best[n];
      const x = r[i];
      return (
        b === null || b === undefined || (x !== null && x !== undefined && classWorse(x, b) <= 0)
      );
    }),
  );
  const start = Math.max(0, fit);
  let crowded: (PrintPlace | PrintRefused)[] | null = null;
  for (const [i, size] of SIZES.entries()) {
    if (i < start) continue;
    const last = i === SIZES.length - 1;
    const taken = new Map<PageModel, Rect[]>();
    const placed = asks.map((ask, n): PrintPlace | PrintRefused | null => {
      const own = taken.get(ask.page) ?? [];
      const room = roomOf(model, doc, ask, own);
      const most = kept.get(ask.page.key);
      const p =
        most !== undefined
          ? atMost(room, most)
          : best[n] === null
            ? null
            : (placeAt(room, size)?.place ?? null);
      if (p !== null) {
        taken.set(ask.page, [...own, p.box]);
        return p.outside ? { ...p, holds: fitting(room, insideRoom) } : p;
      }
      const refused = last || best[n] === null || most !== undefined;
      const fits = refused ? fitting(room, placeAt) : 0;
      return refused ? { fits, of: ask.text.length, room: room.rooms.length > 0 } : null;
    });
    if (!placed.every((p): p is PrintPlace | PrintRefused => p !== null)) continue;
    // An earlier note may have taken a room at this size that holds both at a smaller one.
    const lost = placed.some((p, n) => "box" in p && p.outside && best[n]?.outside === false);
    if (!lost) return { placed };
    crowded ??= placed;
  }
  if (crowded === null) throw new Error("the least size placed no save");
  return { placed: crowded };
}
