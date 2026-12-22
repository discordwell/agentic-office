// How a text page's character is drawn: its size, the way its line runs, and how far its font moves on after it.
import type { WrappedPdfiumModule } from "@embedpdf/pdfium";
import type { Glyph } from "./pdfium-blanks.ts";

const floats = (l: WrappedPdfiumModule, at: number): [number, number, number, number] => {
  const f = (k: number): number => l.pdfium.getValue(at + k, "float") as number;
  return [f(0), f(4), f(8), f(12)];
};

/** How a text object sets its characters: their size, the way their line runs, and its font (0 for none). */
export interface Setting {
  readonly size: number;
  readonly along: readonly [number, number];
  /** Points a font's width of 1 at size 1 takes on the page. */
  readonly stretch: number;
  readonly level: boolean;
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
  const [a, b, c, d] = l.FPDFText_GetMatrix(t, i, m) ? floats(l, m) : [1, 0, 0, 1];
  const scale = Math.sqrt(Math.abs(a * d - b * c));
  const long = Math.hypot(a, b);
  return {
    size: scale > 0 ? set * scale : set,
    along: long > 0 ? [a / long, b / long] : [1, 0],
    stretch: set * long,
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
    width = known ? floats(l, m)[0] * s.stretch : 0;
    s.widths.set(code, width);
  }
  const boxed = s.level && l.FPDFText_GetLooseCharBox(t, i, m);
  const [left, , right] = boxed ? floats(l, m) : [0, 0, 0];
  return { size: s.size, along: s.along, width, box: right - left };
}
