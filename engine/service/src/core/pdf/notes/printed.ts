// A note printed on the page: a free-text annotation whose text is drawn in Helvetica, its signs of arithmetic in
// Symbol (symbols.ts), with no border and no ground, in blue or the ink its line names beside what it marks, apart from the page's own text, or in white inside the black box
// it labels. Where it goes
// is printed-place.ts's. It is for what a reader of the printed page must see; a sticky note's text shows only on
// screen, when its icon is opened.
import type { NoteInk, Rect } from "@agentic-office/types";
import {
  dictOf,
  pdfArray,
  pdfDict,
  pdfName,
  pdfNum,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { num } from "../fill/appearance.ts";
import { baseNames, glyphChar } from "../fill/encodings.ts";
import { fontFrom, textWidth, type DrawFont } from "../fill/fonts.ts";
import { wrap } from "../fill/layout.ts";
import type { PageModel, PdfModel } from "../read/index.ts";
import { bounds, contentOn } from "./place.ts";
import { inkFill } from "./inks.ts";
import { isSign, shown, withSigns } from "./symbols.ts";
import { turnMatrix } from "./space.ts";

/**
 * The sizes a save's printed notes are tried at, from the largest down by a step to the least a note reads at on
 * paper. A note that has no room at the least size is refused, never cut or set smaller.
 */
export const PRINTED_SIZE = 9;
export const LEAST_SIZE = 8;
export const SIZE_STEP = 0.5;
/** Line pitch, as a share of the size. */
const LEADING = 1.15;
/** Helvetica's reach above and below the baseline, its parentheses' included, as shares of the size. */
const ABOVE = 0.74;
const BELOW = 0.21;
/**
 * The room a printed note's box leaves on each side of its text: Preview draws a free-text box's text again inset by
 * about this, and a box exactly the text's height loses its last line's descenders there.
 */
export const PRINT_PAD = 2;
/** The most lines a note is wrapped to, and the widest they run however wide the room. */
export const MOST_LINES = 5;
const LINE_W = 432;
/**
 * The least room between a printed note and the page's edge, where a printer still prints it: the most macOS's generic
 * printer leaves unprinted, 18.6 pt at a Letter page's top and foot (16.6 at its sides, 16.84 round A4; ImageableArea
 * in PrintCore's Generic.ppd), rounded up.
 */
export const PRINT_EDGE = 19;
/** The least room between a printed note and the page's own text and drawings, so it reads apart from them. */
export const CLEAR = 6;

/**
 * A text's colour: black typed into a form's place, white inside a black box, and beside what a note marks the ink its
 * line names, or blue (inks.ts).
 */
export type Ink = "black" | "white" | NoteInk;
const fillOf = (ink: Ink): string =>
  ink === "black" ? "0 g" : ink === "white" ? "1 g" : inkFill(ink);
/** A printed text's default appearance, Helvetica at its size in its colour. */
export const printedDa = (size: number, ink: Ink = "black"): string =>
  `/Helv ${size} Tf ${fillOf(ink)}`;

const HELVETICA: PdfValue = pdfDict([
  ["Type", pdfName("Font")],
  ["Subtype", pdfName("Type1")],
  ["BaseFont", pdfName("Helvetica")],
  ["Encoding", pdfName("WinAnsiEncoding")],
]);
/**
 * A standard 14 font as Helvetica is that has a built-in encoding of its own, as Symbol and ZapfDingbats have: the same
 * dictionary but for those.
 */
export const builtInFont = (base: string): PdfValue =>
  pdfDict([
    ...[...(dictOf(HELVETICA) ?? [])].filter(([k]) => k !== "BaseFont" && k !== "Encoding"),
    ["BaseFont", pdfName(base)],
  ]);
const SYMBOL = builtInFont("Symbol");

/** A printed note's drawing's resources: Helvetica as /Helv, Symbol as /Sym. */
export const printedResources = (): [string, PdfValue][] => [
  ["Resources", pdfDict([["Font", pdfDict([["Helv", HELVETICA], ["Sym", SYMBOL]])]])],
];

/** The /Matrix that turns a drawing made upright as its page is shown with the page (space.ts); none unturned. */
export function turnedKeys(page: PageModel): [string, PdfValue][] {
  const m = turnMatrix(page);
  return m === null ? [] : [["Matrix", pdfArray(m.map(pdfNum))]];
}

/** Helvetica in WinAnsiEncoding, the font a printed note is drawn in, every viewer has it, with Symbol's signs. */
export function printedFont(doc: ObjectDoc): DrawFont {
  const font = fontFrom(doc, "Helv", HELVETICA);
  if (font === null) throw new Error("Helvetica did not load");
  return withSigns(font);
}

const WIN_ANSI: ReadonlySet<string> = new Set(
  baseNames("WinAnsiEncoding").flatMap((n) => {
    const c = n === "" ? null : glyphChar(n);
    return c === null ? [] : [c];
  }),
);

/**
 * The characters of `text` that Helvetica's WinAnsiEncoding has no code for, Symbol's signs among them unless `signs`:
 * a printed note draws those, an answer and a stamp, written into the page with Helvetica alone, do not.
 */
export const unprintable = (text: string, signs: boolean): string[] => [
  ...new Set(
    Array.from(text.replace(/\r\n|\r|\n/gu, "")).filter(
      (c) => !WIN_ANSI.has(c) && !(signs && isSign(c)),
    ),
  ),
];

export const wide = (font: DrawFont, s: string, size: number): number =>
  textWidth(font, font.encode(s).codes, size);

/**
 * The narrowest width that keeps the text on as many lines as `room` does, its lines so wrapped: a long text's lines
 * come out about even, with no last word alone under a full line. Never narrower than its widest word, which a
 * narrower wrap cuts.
 */
export function balanced(font: DrawFont, text: string, size: number, room: number): string[] {
  const lines = wrap(font, text, size, room);
  if (lines.length < 2) return lines;
  const word = Math.max(...text.split(/\s+/u).map((w) => wide(font, w, size)));
  let [lo, hi] = [Math.min(word, room), room];
  while (hi - lo > 0.5) {
    const mid = (lo + hi) / 2;
    if (wrap(font, text, size, mid).length === lines.length) hi = mid;
    else lo = mid;
  }
  return wrap(font, text, size, hi);
}

/** A printed note's text as drawn: its lines, the box they fill, and its first baseline `base` below the box's top. */
export interface PrintedLayout {
  readonly lines: readonly string[];
  readonly size: number;
  readonly ink: Ink;
  readonly centred: boolean;
  readonly w: number;
  readonly h: number;
  readonly base: number;
}

/** How far below its box's top a printed note's first baseline lies at `size`. */
export const baseOf = (size: number): number => size * ABOVE + PRINT_PAD;

/** The height of a printed note's box of so many lines at `size`. */
export const heightOf = (size: number, lines: number): number =>
  size * (ABOVE + BELOW + LEADING * (lines - 1)) + 2 * PRINT_PAD;

export const laidOf = (font: DrawFont, lines: string[], size: number, ink: Ink): PrintedLayout => ({
  lines,
  size,
  ink,
  centred: ink === "white",
  w: Math.max(...lines.map((l) => wide(font, l, size))) + 2 * PRINT_PAD,
  h: heightOf(size, lines.length),
  base: baseOf(size),
});

/**
 * The layouts of `text` at `size` within `room` points across, the fewest lines first, then one more line at a time to
 * MOST_LINES, each wrapped into lines of about even length; none where a word is wider than the room.
 */
export function layoutsIn(
  font: DrawFont,
  text: string,
  size: number,
  room: number,
  ink: Ink,
): PrintedLayout[] {
  const across = Math.min(room, LINE_W) - 2 * PRINT_PAD;
  const word = Math.max(...text.split(/\s+/u).map((w) => wide(font, w, size)));
  if (word > across) return [];
  const one = wide(font, text.replace(/\s+/gu, " "), size);
  const out: PrintedLayout[] = [];
  for (let n = 1; n <= MOST_LINES; n++) {
    // Never narrower than its widest word, which a narrower wrap would break inside.
    const lines = balanced(font, text, size, Math.max(word, Math.min(across, one / n + size)));
    if (lines.length > MOST_LINES || out.some((o) => o.lines.length === lines.length)) continue;
    if (lines.every((l) => wide(font, l, size) <= across)) out.push(laidOf(font, lines, size, ink));
  }
  return out.sort((a, b) => a.lines.length - b.lines.length);
}

/** The sizes a save tries, the largest first. */
export const SIZES: readonly number[] = Array.from(
  { length: Math.round((PRINTED_SIZE - LEAST_SIZE) / SIZE_STEP) + 1 },
  (_, k) => PRINTED_SIZE - k * SIZE_STEP,
);

/** The text's lines in its colour, from its first baseline down, flush left or centred, with no border and no ground. */
export function printedStream(doc: ObjectDoc, laid: PrintedLayout): string {
  const font = printedFont(doc);
  const pitch = laid.size * LEADING;
  const lines = laid.lines.map((l, i) => {
    const x = laid.centred ? (laid.w - wide(font, l, laid.size)) / 2 : PRINT_PAD;
    const y = laid.h - laid.base - i * pitch;
    return `1 0 0 1 ${num(x)} ${num(y)} Tm ${shown(font.encode(l).codes, laid.size)}`;
  });
  return ["BT", printedDa(laid.size, laid.ink), ...lines, "ET"].join("\n");
}

/** Strips along the page's edges, `depth` points deep, that no printed mark may cover. */
export function edgesOf(page: PageModel, depth: number = PRINT_EDGE): Rect[] {
  const a = bounds(page);
  return [
    { ...a, bottom: a.top + depth },
    { ...a, top: a.bottom - depth },
    { ...a, x1: a.x0 + depth },
    { ...a, x0: a.x1 - depth },
  ];
}

/**
 * The page's own text and drawings that a printed mark keeps CLEAR from: its glyphs, fields, filled shapes, images and
 * stamps. Its ruled lines it only never crosses, as place.ts keeps them, so a note about a table's cell can stay in it.
 */
export function ownContent(model: PdfModel, page: PageModel): Rect[] {
  const lines: ReadonlySet<object> = new Set(page.strokes);
  return contentOn(model, page, 0).filter((r) => !lines.has(r));
}
