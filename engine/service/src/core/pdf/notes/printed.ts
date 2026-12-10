// A note printed on the page: a free-text annotation whose text is drawn in Helvetica in a box with a thin border,
// sized to its text and placed as a note's icon is (place.ts), and further: a quarter inch from the page's edge and
// 6 pt from its own text and drawings. It is for what a reader of the printed page must see; a sticky note's text
// shows only on screen, when its icon is opened.
import type { Rect } from "@agentic-office/types";
import { pdfDict, pdfName, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { num, stringOf } from "../fill/appearance.ts";
import { baseNames, glyphChar } from "../fill/encodings.ts";
import { fontFrom, textWidth, type DrawFont } from "../fill/fonts.ts";
import { wrap } from "../fill/layout.ts";
import type { PageModel, PdfModel } from "../read/index.ts";
import { othersBeside, rowsOf, type Row } from "./level.ts";
import {
  BESIDE,
  besideMark,
  bounds,
  contentOn,
  EDGE,
  gapTo,
  marginRoom,
  nearMark,
  placeMark,
  type MarkPlace,
} from "./place.ts";

/** The text's largest size, in points. */
export const PRINTED_SIZE = 9;
/**
 * The sizes a note's text is tried at beside what it is about, before it moves away from it: 6 pt is the floor a
 * printed form's small print reads at (rows away).
 */
const SIZES = [PRINTED_SIZE, 8, 7, 6] as const;
const LEADING = 1.2;
/**
 * The room between the text and the border: 4 points, or 1 where only a tight box fits, as in a table's row 13 points
 * high (else notes leave their boxes' cells).
 */
const PADS = [4, 1] as const;
/** The narrowest box a margin is used for at 9 pt, the widest box of several lines, and of one line. */
const MIN_W = 96;
const MAX_W = 216;
const LINE_W = 432;
/** How much nearer a smaller size's place must be to be chosen over a larger size's, away from the target. */
const NEARER = 18;
/**
 * The least room between a printed box and the page's edge, a quarter inch: a printer with a wide unprinted margin
 * cuts off a box nearer the edge.
 */
export const PRINT_EDGE = 18;
/** The least room between a printed box and the page's own text and drawings, so it reads apart from them. */
export const CLEAR = 6;
/** A printed note's default appearance, Helvetica at its size. */
export const printedDa = (size: number): string => `/Helv ${size} Tf 0 g`;

const HELVETICA: PdfValue = pdfDict([
  ["Type", pdfName("Font")],
  ["Subtype", pdfName("Type1")],
  ["BaseFont", pdfName("Helvetica")],
  ["Encoding", pdfName("WinAnsiEncoding")],
]);

/** A printed note's drawing's resources: Helvetica as /Helv. */
export const printedResources = (): [string, PdfValue][] => [
  ["Resources", pdfDict([["Font", pdfDict([["Helv", HELVETICA]])]])],
];

/** Helvetica in WinAnsiEncoding, the font a printed note is drawn in: every viewer has it. */
export function printedFont(doc: ObjectDoc): DrawFont {
  const font = fontFrom(doc, "Helv", HELVETICA);
  if (font === null) throw new Error("Helvetica did not load");
  return font;
}

const WIN_ANSI: ReadonlySet<string> = new Set(
  baseNames("WinAnsiEncoding").flatMap((n) => {
    const c = n === "" ? null : glyphChar(n);
    return c === null ? [] : [c];
  }),
);

/** The characters of `text` a printed note cannot draw: Helvetica's WinAnsiEncoding has no code for them. */
export const unprintable = (text: string): string[] => [
  ...new Set(Array.from(text.replace(/\r\n|\r|\n/gu, "")).filter((c) => !WIN_ANSI.has(c))),
];

export interface PrintedLayout {
  readonly lines: readonly string[];
  readonly size: number;
  readonly pad: number;
  readonly w: number;
  readonly h: number;
}

/** The text wrapped within `room` points less the padding, the box as wide as its widest line. */
function layout(
  font: DrawFont,
  text: string,
  room: number,
  size: number,
  pad: number,
): PrintedLayout {
  const lines = wrap(font, text, size, room - 2 * pad);
  const widest = Math.max(...lines.map((l) => textWidth(font, font.encode(l).codes, size)));
  return {
    lines,
    size,
    pad,
    w: Math.ceil(widest + 2 * pad),
    h: Math.ceil(lines.length * size * LEADING + 2 * pad),
  };
}

/**
 * The layouts a box is tried at, the largest size first, a padded box before a tight one: on one line, then on two to
 * five, as wide as the margin beside it allows, and the widest and the narrowest of several lines; never so narrow
 * that a word breaks.
 */
function layoutsOf(font: DrawFont, text: string, room: number): PrintedLayout[] {
  const out: PrintedLayout[] = [];
  const words = text.split(/\s+/u);
  for (const size of SIZES)
    for (const pad of PADS) {
      const one = layout(font, text, LINE_W, size, pad);
      const shares = [2, 3, 4, 5].map((n) => Math.ceil(one.w / n) + size);
      const min = Math.round((MIN_W * size) / PRINTED_SIZE);
      const word = Math.max(...words.map((w) => textWidth(font, font.encode(w).codes, size)));
      const widths = [LINE_W, ...shares, ...(room > 0 ? [Math.min(room, MAX_W)] : []), MAX_W, min];
      const laid = widths
        .filter((w, i) => i === 0 || w >= word + 2 * pad)
        .map((w) => layout(font, text, w, size, pad))
        .filter((l) => l.w <= LINE_W);
      out.push(...laid.filter((l, i) => laid.findIndex((o) => o.w === l.w && o.h === l.h) === i));
    }
  return out;
}

type Placed = { readonly place: MarkPlace; readonly laid: PrintedLayout; readonly d: number };

/** The nearest of `found`, a larger size when it is about as near: within NEARER points of the nearest. */
function nearestOf(found: readonly Placed[]): Placed | null {
  const d = Math.min(...found.map((f) => f.d));
  const near = found.filter((f) => f.d <= d + NEARER);
  return near.sort((a, b) => b.laid.size - a.laid.size || a.d - b.d)[0] ?? null;
}

/** The best of the places beside the target: the largest size, then the fewest lines, then the nearest. */
const besideOf = (found: readonly Placed[]): Placed | null =>
  [...found]
    .filter((f) => f.d <= BESIDE)
    .sort(
      (a, b) => b.laid.size - a.laid.size || a.laid.lines.length - b.laid.lines.length || a.d - b.d,
    )[0] ?? null;

/**
 * The best place level with the target whose box runs beside no other row of the page: the fewest lines, no taller
 * than its text needs, then the largest size, within BESIDE points and the nearest. A box four lines tall in a narrow
 * margin beside a table's row reads as about the rows under it.
 */
function aloneOf(rows: readonly Row[], target: Rect, found: readonly Placed[]): Placed | null {
  const near = (f: Placed): number => (f.d <= BESIDE ? 0 : 1);
  return (
    found
      .filter((f) => othersBeside(rows, target, f.place.box).length === 0)
      .sort(
        (a, b) =>
          a.laid.lines.length - b.laid.lines.length ||
          b.laid.size - a.laid.size ||
          near(a) - near(b) ||
          a.d - b.d,
      )[0] ?? null
  );
}

/** Strips along the page's edges, PRINT_EDGE deep, that no printed box may cover. */
export function edgesOf(page: PageModel): Rect[] {
  const a = bounds(page);
  const e = PRINT_EDGE;
  return [
    { ...a, bottom: a.top + e },
    { ...a, top: a.bottom - e },
    { ...a, x1: a.x0 + e },
    { ...a, x0: a.x1 - e },
  ];
}

/**
 * The page's own text and drawings that a printed box keeps CLEAR from: its glyphs, fields, filled shapes and images.
 * Its ruled lines it only never crosses, as place.ts keeps them, so a note about a table's cell can stay in its row.
 */
export function ownContent(model: PdfModel, page: PageModel): Rect[] {
  const lines = new Set(page.strokes);
  return contentOn(model, page, 0).filter((r) => !lines.has(r));
}

/** The page's own content (ownContent), each grown by CLEAR all round. */
const halosOf = (model: PdfModel, page: PageModel): Rect[] =>
  ownContent(model, page).map((r) => ({
    x0: r.x0 - CLEAR,
    top: r.top - CLEAR,
    x1: r.x1 + CLEAR,
    bottom: r.bottom + CLEAR,
  }));

/** A printed box nearer the page's edge than PRINT_EDGE or its own text and drawings than CLEAR, and a place clear of both. */
export interface PrintFault {
  /** Points from the page's nearest edge, when under PRINT_EDGE. */
  readonly edge: number | null;
  /** Points from the page's nearest text or drawing, when under CLEAR. */
  readonly clear: number | null;
  /** The place clear of both nearest what the note is about, anywhere on the page; null when there is none. */
  readonly free: Rect | null;
}
export interface PrintedPlace {
  readonly place: MarkPlace;
  readonly laid: PrintedLayout;
  /** Measured on the box as placed: null when it keeps both rooms. */
  readonly fault: PrintFault | null;
}

/** How the box as placed keeps the page's edge and its own content, with the nearest place that keeps both. */
function faultOf(
  model: PdfModel,
  page: PageModel,
  target: Rect,
  p: { readonly place: MarkPlace; readonly laid: PrintedLayout },
  clearOf: readonly Rect[],
): PrintFault | null {
  const [a, b] = [bounds(page), p.place.box];
  const edge = Math.min(b.x0 - a.x0, b.top - a.top, a.x1 - b.x1, a.bottom - b.bottom);
  const clear = gapTo(b, ownContent(model, page));
  // A place the strict search chose touches its halo or the edge's strip: a hair under is rounding, not a fault.
  const short = {
    edge: edge < PRINT_EDGE - 0.5 ? edge : null,
    clear: clear < CLEAR - 0.5 ? clear : null,
  };
  if (short.edge === null && short.clear === null) return null;
  const reach = Math.max(a.x1 - a.x0, a.bottom - a.top);
  return {
    ...short,
    free: nearMark(model, page, target, p.laid, clearOf, reach)?.place.box ?? null,
  };
}

/**
 * Where a printed note about `target` goes and how its text is laid out, PRINT_EDGE from the page's edge and CLEAR from
 * its own text and drawings: beside it, level and within BESIDE points, at the largest size from 9 pt down to 6 pt
 * that has such a place; else the nearest place level with it or straight above or below it, at any of those sizes, a
 * larger one when about as near. Where no place keeps both, a place that keeps the edge; else the nearest free place
 * however near the edge, or over the content, which write.ts turns into a sticky note. A box nearer than either room
 * carries its fault, which the receipt names with the nearest place that keeps both.
 */
export function placePrinted(
  model: PdfModel,
  doc: ObjectDoc,
  page: PageModel,
  target: Rect,
  text: string,
  taken: readonly Rect[],
): PrintedPlace {
  const room = Math.max(0, marginRoom(model, page, target) - (PRINT_EDGE - EDGE) - CLEAR);
  const all = layoutsOf(printedFont(doc), text, room);
  const edged = [...taken, ...edgesOf(page)];
  const strict = [...edged, ...halosOf(model, page)];
  const measured = (p: {
    readonly place: MarkPlace;
    readonly laid: PrintedLayout;
  }): PrintedPlace => ({
    ...p,
    fault: p.place.where === "over" ? null : faultOf(model, page, target, p, strict),
  });
  for (const kept of [strict, edged]) {
    const found = searched(model, page, target, all, kept);
    if (found !== null) return measured(found);
  }
  const laid = all[0];
  if (laid === undefined) throw new Error("no layout was tried");
  return measured({ place: placeMark(model, page, target, laid, taken), laid });
}

/**
 * The place beside the target, else the nearest, of the layouts `all`, clear of `kept`; null when none is free. A place
 * so chosen whose box runs beside other rows gives way to a place level with the target that runs beside none
 * (aloneOf). Never a far margin in small type where a nearer place holds the note on its own.
 */
function searched(
  model: PdfModel,
  page: PageModel,
  target: Rect,
  all: readonly PrintedLayout[],
  kept: readonly Rect[],
): { readonly place: MarkPlace; readonly laid: PrintedLayout } | null {
  const found: Placed[] = [];
  for (const laid of all) {
    const place = besideMark(model, page, target, laid, kept);
    if (place !== null) found.push({ place, laid, d: gapTo(place.box, [target]) });
  }
  const rows = rowsOf(page);
  const level = aloneOf(rows, target, found);
  // The place chosen gives way to the level one when it runs beside other rows or needs more lines than it.
  const own = (p: Placed): Placed =>
    level !== null &&
    (othersBeside(rows, target, p.place.box).length > 0 ||
      level.laid.lines.length < p.laid.lines.length)
      ? level
      : p;
  const beside = besideOf(found);
  if (beside !== null) return own(beside);
  // One layout a size for the search all round, the first a size has: that search is the costly one.
  for (const laid of all.filter((l, i) => all.findIndex((o) => o.size === l.size) === i)) {
    const near = nearMark(model, page, target, laid, kept);
    if (near !== null) found.push({ place: near.place, laid, d: near.d });
  }
  const best = nearestOf(found);
  return best === null ? null : own(best);
}

/** The box's drawing, in its own space: a white ground, a grey border and the lines from the top. */
export function printedStream(
  doc: ObjectDoc,
  laid: PrintedLayout,
): {
  readonly dict: [string, PdfValue][];
  readonly content: string;
} {
  const font = printedFont(doc);
  const pitch = laid.size * LEADING;
  const lines = laid.lines.map((l, i) => {
    const y = laid.h - laid.pad - laid.size * 0.8 - i * pitch;
    return `1 0 0 1 ${num(laid.pad)} ${num(y)} Tm ${stringOf(font, font.encode(l).codes)} Tj`;
  });
  const content = [
    `q 1 g 0 0 ${num(laid.w)} ${num(laid.h)} re f Q`,
    `q 0.35 G 0.75 w 0.375 0.375 ${num(laid.w - 0.75)} ${num(laid.h - 0.75)} re S Q`,
    "BT",
    printedDa(laid.size),
    ...lines,
    "ET",
  ].join("\n");
  return { dict: printedResources(), content };
}
