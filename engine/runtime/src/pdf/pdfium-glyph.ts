// How a text page's character is drawn: its size, the way its line runs, and how far its font moves on after it.
import type { WrappedPdfiumModule } from "@embedpdf/pdfium";
import type { Glyph } from "./pdfium-blanks.ts";
import { float32 } from "./pdfium-direct.ts";

/** How a text object sets its characters: their size, the way their line runs, and its font (0 for none). */
export interface Setting {
  readonly size: number;
  readonly along: readonly [number, number];
  /** Points a font's width of 1 at size 1 takes on the page. */
  readonly stretch: number;
  readonly level: boolean;
  /** Its letters are turned half round from its matrix, as a size below 0 turns them. */
  readonly turned: boolean;
  readonly font: number;
  /** The font's own widths, by character, in points at its size here. */
  readonly widths: Map<number, number>;
}

/**
 * The setting of the text object that draws character `i` of text page `t`; `m` holds 24 bytes. FPDFText_GetFontSize is
 * the /Tf operand alone, 1 in files that scale text by the matrix, so the matrix's scale (the root of its determinant)
 * multiplies it; the matrix's first row is the way its line runs.
 */
export function settingOf(l: WrappedPdfiumModule, t: number, i: number, m: number): Setting {
  const set = l.FPDFText_GetFontSize(t, i);
  const [a, b, c, d] = l.FPDFText_GetMatrix(t, i, m)
    ? [float32(l, m), float32(l, m + 4), float32(l, m + 8), float32(l, m + 12)]
    : [1, 0, 0, 1];
  const scale = Math.sqrt(Math.abs(a * d - b * c));
  // A size below 0 draws the letters turned half round from the way its matrix says.
  const long = Math.hypot(a, b) * (set < 0 ? -1 : 1);
  return {
    size: Math.abs(scale > 0 ? set * scale : set),
    along: long === 0 ? [1, 0] : [a / long, b / long],
    stretch: set * long,
    turned: set < 0,
    level: b === 0,
    font: l.FPDFTextObj_GetFont(l.FPDFText_GetTextObject(t, i)),
    widths: new Map(),
  };
}

/**
 * Character `i` of text page `t`, `code` its code point, set as `s`; `m` holds 24 bytes. PDFium's loose box is the
 * font's width and the glyph's own box together, on a line across.
 */
export function drawnGlyph(
  l: WrappedPdfiumModule,
  t: number,
  i: number,
  code: number,
  s: Setting,
  m: number,
): Pick<Glyph, "size" | "along" | "width" | "box"> {
  let width = s.widths.get(code);
  if (width === undefined) {
    const known = s.font !== 0 && l.FPDFFont_GetGlyphWidth(s.font, code, 1, m);
    width = known ? float32(l, m) * s.stretch : 0;
    s.widths.set(code, width);
  }
  const boxed = s.level && l.FPDFText_GetLooseCharBox(t, i, m);
  return { size: s.size, along: s.along, width, box: boxed ? float32(l, m + 8) - float32(l, m) : 0 };
}

/** A letter whose box is taller than its font's size this many times shows that the size is none. */
const NO_SIZE = 2;
/** The tallest letters' box, of the em of an ordinary typeface. */
const TALLEST = 0.75;

interface Sized {
  readonly font: number;
  readonly size: number;
  readonly height: number;
}
/**
 * The sizes of a page's characters. A font whose glyphs are drawings (Type 3) may set them in units of its own, so that
 * its size is a hundredth of what it draws: the em is then told by the tallest letter it draws at that size.
 */
export function sizesOf(chars: readonly Sized[]): number[] {
  const key = (c: Sized): string => `${c.font} ${c.size.toFixed(3)}`;
  const tallest = new Map<string, number>();
  for (const c of chars) if (c.height > NO_SIZE * c.size) tallest.set(key(c), Math.max(tallest.get(key(c)) ?? 0, c.height));
  if (tallest.size === 0) return chars.map((c) => c.size);
  return chars.map((c) => {
    const tall = tallest.get(key(c));
    return tall === undefined ? c.size : tall / TALLEST;
  });
}
