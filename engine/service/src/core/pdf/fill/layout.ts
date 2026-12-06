// Where a value's text goes inside a widget: 2 pt of padding inside the border, /Q alignment, one character centred
// per cell for a comb, lines wrapped on spaces by the font's widths for a multiline field, and a size of 0 made the
// largest size up to 12 that fits, never under 4. That size must also fit the layout Apple's PDFKit makes of /V,
// since the fill stores it in /DA; fit.ts goes under that floor only where nothing at or above it shows a one-line
// box's value whole.
import { AUTO_SIZES, DA_FLOOR } from "../objects/index.ts";
import { textWidth, type DrawFont } from "./fonts.ts";

export const PAD = 2;
const MAX_AUTO = AUTO_SIZES.most;
const MIN_AUTO = AUTO_SIZES.least;
export const LEADING = 1.1;
// PDFKit (Preview, Safari, iOS) lays /V out itself, in less room than this drawing, at /DA's size rounded to a whole
// point, and at 12 pt when a multiline field's size is automatic. Measured on one-line date boxes 60 and 66 pt wide,
// two-line boxes 96 and 84 pt wide, and a 504 by 30 pt Helvetica box at sizes 5.2 to 12 and at 18 and 60 pt tall:
// one line shows whole within the box's width less 11 pt; in a multiline box words wrap with the
// space after them, and lines sit 1.15 times the size apart within the box's height less 5 pt.
const VIEWER_INSET = 11;
const VIEWER_LEADING = 1.15;
const VIEWER_INSET_HEIGHT = 5;
const VIEWER_AUTO = 12;
// A word wider than a line PDFKit cuts by characters within the box's width less 6 pt, not less the room a word and
// its space take: measured in Preview's engine with "04/08/2026" in Times boxes 21.85, 26, 30 and 36 pt
// wide at 6 to 9 pt, where a 21.85 pt box set at 7 pt shows "04/0" over "8/20" and cuts the rest.
const VIEWER_CHAR_INSET = 6;

/** One run of text at its baseline's start, in the form's own space. */
export interface Placed {
  readonly text: string;
  readonly codes: readonly number[];
  readonly x: number;
  readonly y: number;
}
export interface Box {
  readonly w: number;
  readonly h: number;
}

const height = (font: DrawFont): number => (font.ascent - font.descent) / 1000;
const floorTenth = (n: number): number => Math.floor(n * 10) / 10;

/** The baseline that centres one line of `size` in the box's height. */
const middle = (font: DrawFont, box: Box, size: number): number =>
  (box.h - height(font) * size) / 2 - (font.descent * size) / 1000;

/** Where a line starts by /Q; a line wider than its room starts at the left, so its start shows. */
function lineX(box: Box, width: number, quadding: 0 | 1 | 2): number {
  if (width > box.w - 2 * PAD) return PAD;
  if (quadding === 1) return (box.w - width) / 2;
  if (quadding === 2) return box.w - PAD - width;
  return PAD;
}

const codesOf = (font: DrawFont, text: string): readonly number[] => font.encode(text).codes;

function autoSize(fits: (size: number) => boolean): number {
  for (let size = MAX_AUTO; size > MIN_AUTO; size = Math.round((size - 0.5) * 10) / 10)
    if (fits(size)) return size;
  return MIN_AUTO;
}

// Rounded up: a size the fill writes into /DA is never under DA_FLOOR of the size it would draw.
const floorOf = (top: number): number =>
  Math.max(MIN_AUTO, Math.ceil(top * DA_FLOOR * 10 - 1e-6) / 10);

/** The largest tenth from `top` down to its floor at which `fits` holds, or null. */
function largest(top: number, fits: (size: number) => boolean): number | null {
  const least = floorOf(top);
  for (let size = top; size >= least - 1e-6; size = Math.round((size - 0.1) * 10) / 10)
    if (fits(size)) return size;
  return null;
}

/** Where PDFKit cuts a value nothing stored makes whole: the size it lays /V out at, and the floor searched to. */
export interface ViewerCut {
  readonly at: number;
  readonly least: number;
}
/** The size drawn, whether it goes into /DA, and where PDFKit cuts the value when nothing stored helps. */
interface Sizing {
  readonly size: number;
  readonly store: boolean;
  readonly viewerCut: ViewerCut | null;
}
type Fits = (size: number) => boolean;

/**
 * A fixed size: the largest at which this drawing and PDFKit both show the value whole, stored when under the form's;
 * else the largest at which this drawing does, else the floor, with PDFKit's cut at the form's size.
 */
function fixedSize(given: number, ours: Fits, pdfkit: Fits): Sizing {
  const both = largest(given, (s) => ours(s) && pdfkit(s));
  if (both !== null) return { size: both, store: both < given, viewerCut: null };
  return {
    size: largest(given, ours) ?? floorOf(given),
    store: false,
    viewerCut: pdfkit(given) ? null : { at: given, least: floorOf(given) },
  };
}

/**
 * A multiline automatic size: this drawing's own, unless PDFKit at its 12 pt would cut the value; then the largest
 * size from this drawing's own down to seven tenths of it at which both show it whole, stored in /DA.
 */
function autoMultiSize(ours: Fits, pdfkit: Fits): Sizing {
  const own = autoSize(ours);
  if (pdfkit(VIEWER_AUTO)) return { size: own, store: false, viewerCut: null };
  const both = largest(own, (s) => ours(s) && pdfkit(s));
  if (both !== null) return { size: both, store: true, viewerCut: null };
  return { size: own, store: false, viewerCut: { at: VIEWER_AUTO, least: floorOf(own) } };
}

/**
 * The largest size under `given`'s floor, down to the least an automatic size takes, at which this drawing and PDFKit
 * both show `text` whole, on one line or wrapped; null when none does.
 */
export function underFloor(
  font: DrawFont,
  box: Box,
  text: string,
  given: number,
  multiline: boolean,
): number | null {
  const room = box.w - 2 * PAD;
  const ours = (s: number): boolean =>
    multiline
      ? wrap(font, text, s, room).length * s * LEADING <= box.h - 2 * PAD
      : textWidth(font, codesOf(font, text), s) <= room;
  const next = (s: number): number => Math.round((s - 0.1) * 10) / 10;
  for (let s = next(floorOf(given)); s >= MIN_AUTO - 1e-6; s = next(s))
    if (ours(s) && pdfkitFits(font, box, text, s, multiline)) return s;
  return null;
}

/** How many of the text's characters, from its start, fit within `room` at `size`. */
export function charsWithin(font: DrawFont, text: string, size: number, room: number): number {
  const chars = Array.from(text);
  let n = 0;
  while (
    n < chars.length &&
    textWidth(font, codesOf(font, chars.slice(0, n + 1).join("")), size) <= room + 0.05
  )
    n++;
  return n;
}

/**
 * The lines PDFKit makes of /V at `size`, whose room it wraps within, and how many lines its box shows whole: none in
 * a box too low for one, where PDFKit cuts the first line through the middle, as in a 12.9 pt box at 9.5 pt.
 */
function pdfkitLines(
  font: DrawFont,
  box: Box,
  text: string,
  size: number,
): { readonly lines: string[]; readonly shown: number } {
  const s = Math.round(size);
  const space = textWidth(font, codesOf(font, " "), s);
  return {
    lines: wrap(font, text, s, box.w - 2 * PAD - space, box.w - VIEWER_CHAR_INSET),
    shown: Math.max(0, Math.floor((box.h - VIEWER_INSET_HEIGHT) / (s * VIEWER_LEADING) + 1e-6)),
  };
}

/** Whether PDFKit, laying /V out itself at `size` rounded to a whole point, shows all of it. */
function pdfkitFits(
  font: DrawFont,
  box: Box,
  text: string,
  size: number,
  multiline: boolean,
): boolean {
  const s = Math.round(size);
  if (!multiline) return textWidth(font, codesOf(font, text), s) <= box.w - VIEWER_INSET;
  const { lines } = pdfkitLines(font, box, text, s);
  return lines.length * s * VIEWER_LEADING <= box.h - VIEWER_INSET_HEIGHT;
}

/** What PDFKit shows of /V laid out at `size`, and what it cuts off. */
export function pdfkitShows(
  font: DrawFont,
  box: Box,
  text: string,
  size: number,
  multiline: boolean,
): { readonly shown: string; readonly cut: string } {
  const s = Math.round(size);
  if (!multiline) {
    const chars = Array.from(text);
    const n = charsWithin(font, text, s, box.w - VIEWER_INSET);
    return { shown: chars.slice(0, n).join(""), cut: chars.slice(n).join("") };
  }
  const { lines, shown } = pdfkitLines(font, box, text, s);
  return { shown: lines.slice(0, shown).join(" "), cut: lines.slice(shown).join(" ") };
}

/**
 * The rules crossing the box (points up from its bottom) that a line of /V runs over as PDFKit lays it out, at the
 * size PDFKit uses: the drawn size when the fill stores it in /DA, else the form's, else 12 for an automatic one.
 * Measured with PDFKit on a form's 30 pt address boxes at 7, 8 and 12 pt: PDFKit draws a several-line
 * field's /V itself whatever its appearance stream, NeedAppearances, read-only flag or border say, its first line's
 * box PAD under the box's top; a value that starts with a line break starts a line lower.
 */
export function pdfkitOver(
  font: DrawFont,
  box: Box,
  text: string,
  given: number,
  drawn: { readonly size: number; readonly store: boolean },
  rules: readonly number[],
): number[] {
  const s = Math.round(drawn.store ? drawn.size : given > 0 ? given : VIEWER_AUTO);
  const { lines } = pdfkitLines(font, box, text, s);
  const step = s * VIEWER_LEADING;
  const runs = (depth: number): boolean =>
    lines.some(
      (line, i) =>
        line !== "" && depth > PAD + i * step && depth < PAD + i * step + height(font) * s,
    );
  return rules.filter((r) => runs(box.h - r));
}

/** PDFKit starts a value that starts with a line break a line lower, below what its box prints at its top. */
export const startsLower = (text: string): boolean => /^[\r\n]/u.test(text);

/** What a text field draws: its size, its runs, whether that size goes into /DA, and where PDFKit still cuts. */
export interface Laid {
  readonly size: number;
  readonly runs: Placed[];
  readonly store: boolean;
  readonly viewerCut: ViewerCut | null;
}

/** One line, aligned by /Q. An automatic size PDFKit shrinks to the width itself, so nothing is stored for it. */
export function singleLine(
  font: DrawFont,
  box: Box,
  text: string,
  given: number,
  quadding: 0 | 1 | 2,
): Laid {
  const codes = codesOf(font, text);
  const room = box.w - 2 * PAD;
  const tall = (box.h - 2 * PAD) / height(font);
  const units = textWidth(font, codes, 1);
  const fixed =
    given > 0
      ? fixedSize(
          given,
          (s) => units * s <= room,
          (s) => pdfkitFits(font, box, text, s, false),
        )
      : null;
  const size =
    fixed?.size ??
    Math.max(MIN_AUTO, floorTenth(Math.min(MAX_AUTO, tall, units > 0 ? room / units : MAX_AUTO)));
  const x = lineX(box, textWidth(font, codes, size), quadding);
  return {
    size,
    runs: [{ text, codes, x, y: middle(font, box, size) }],
    store: fixed?.store ?? false,
    viewerCut: fixed?.viewerCut ?? null,
  };
}

/** One character centred in each of `cells` cells. */
export function combCells(
  font: DrawFont,
  box: Box,
  text: string,
  given: number,
  cells: number,
): { size: number; runs: Placed[] } {
  const cell = box.w / cells;
  const chars = Array.from(text);
  const widest = Math.max(1, ...chars.map((c) => textWidth(font, codesOf(font, c), 1)));
  const size =
    given > 0
      ? given
      : Math.max(
          MIN_AUTO,
          floorTenth(Math.min(MAX_AUTO, (box.h - 2 * PAD) / height(font), (cell * 0.9) / widest)),
        );
  const y = middle(font, box, size);
  const runs = chars.map((c, i) => {
    const codes = codesOf(font, c);
    return { text: c, codes, x: i * cell + (cell - textWidth(font, codes, size)) / 2, y };
  });
  return { size, runs };
}

/**
 * A paragraph's words wrapped to `room` at `size`; a word wider than the room is cut by characters, into pieces as wide
 * as `pieces` at most.
 */
export function wrap(
  font: DrawFont,
  text: string,
  size: number,
  room: number,
  pieces: number = room,
): string[] {
  const wide = (s: string): number => textWidth(font, codesOf(font, s), size);
  const cut = (word: string): string[] => {
    if (wide(word) <= room) return [word];
    const out: string[] = [];
    let piece = "";
    for (const ch of word) {
      if (piece !== "" && wide(`${piece}${ch}`) > pieces) {
        out.push(piece);
        piece = ch;
      } else piece += ch;
    }
    out.push(piece);
    return out;
  };
  const lines: string[] = [];
  for (const paragraph of text.split(/\r\n|\r|\n/u)) {
    let line = "";
    for (const word of paragraph.split(" ")) {
      const next = line === "" ? word : `${line} ${word}`;
      if (wide(next) <= room) {
        line = next;
        continue;
      }
      if (line !== "") lines.push(line);
      const parts = cut(word);
      lines.push(...parts.slice(0, -1));
      line = parts.at(-1) ?? "";
    }
    lines.push(line);
  }
  return lines;
}

/** Lines from the top, each aligned by /Q. */
/**
 * Where a block of `block` points sits in the box, as the top of its first line: in the middle of the tallest band
 * between the printed rules that cross the box (`rules`, points up from its bottom) that holds it a point clear of
 * each; with no such band, in the box's middle when it leaves less than a line free, as one line does, else from the
 * top. A form's box may reach above its row, and lines set from its top would sit on the rule.
 */
function blockTop(box: Box, block: number, line: number, rules: readonly number[]): number {
  const cuts = [0, ...rules.filter((r) => r > 0 && r < box.h).sort((a, b) => a - b), box.h];
  const bands = cuts.slice(1).map((hi, i) => ({ lo: cuts[i] ?? 0, hi }));
  const fit = bands
    .filter((b) => b.hi - b.lo - 2 >= block)
    .sort((a, b) => b.hi - b.lo - (a.hi - a.lo))[0];
  if (rules.length > 0 && fit !== undefined) return (fit.lo + fit.hi) / 2 + block / 2;
  const free = box.h - 2 * PAD - block;
  return box.h - PAD - (free > 0 && free < line ? free / 2 : 0);
}

export function multiLine(
  font: DrawFont,
  box: Box,
  text: string,
  given: number,
  quadding: 0 | 1 | 2,
  rules: readonly number[] = [],
): Laid {
  const room = box.w - 2 * PAD;
  const fits = (size: number): boolean =>
    wrap(font, text, size, room).length * size * LEADING <= box.h - 2 * PAD;
  const pdfkit = (s: number): boolean => pdfkitFits(font, box, text, s, true);
  const sizing = given > 0 ? fixedSize(given, fits, pdfkit) : autoMultiSize(fits, pdfkit);
  const size = sizing.size;
  const lines = wrap(font, text, size, room);
  const top =
    blockTop(box, lines.length * size * LEADING, size * LEADING, rules) -
    (font.ascent * size) / 1000;
  const runs = lines.map((line, i) => {
    const codes = codesOf(font, line);
    return {
      text: line,
      codes,
      x: lineX(box, textWidth(font, codes, size), quadding),
      y: top - i * size * LEADING,
    };
  });
  return { size, runs, store: sizing.store, viewerCut: sizing.viewerCut };
}
