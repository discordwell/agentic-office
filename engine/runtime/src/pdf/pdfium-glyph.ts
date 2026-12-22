// How a text page's character is drawn: its size, the way its line runs, and how far its font moves on after it.
import type { WrappedPdfiumModule } from "@embedpdf/pdfium";
import type { Glyph } from "./pdfium-blanks.ts";

const floats = (l: WrappedPdfiumModule, at: number): [number, number, number, number] => {
  const f = (k: number): number => l.pdfium.getValue(at + k, "float") as number;
  return [f(0), f(4), f(8), f(12)];
};

/**
 * Character `i` of text page `t`; `m` holds 24 bytes. FPDFText_GetFontSize is the /Tf operand alone, 1 in files that
 * scale text by the matrix, so the matrix's scale (the root of its determinant) multiplies it; the matrix's first row
 * is the way its line runs. PDFium's loose box is the font's width and the glyph's own box together, on a line across.
 */
export function drawnGlyph(
  l: WrappedPdfiumModule,
  t: number,
  i: number,
  m: number,
): Pick<Glyph, "size" | "along" | "width" | "box"> {
  const set = l.FPDFText_GetFontSize(t, i);
  const [a, b, c, d] = l.FPDFText_GetMatrix(t, i, m) ? floats(l, m) : [1, 0, 0, 1];
  const scale = Math.sqrt(Math.abs(a * d - b * c));
  const long = Math.hypot(a, b);
  const font = l.FPDFTextObj_GetFont(l.FPDFText_GetTextObject(t, i));
  const known = font !== 0 && l.FPDFFont_GetGlyphWidth(font, l.FPDFText_GetUnicode(t, i), 1, m);
  const width = known ? floats(l, m)[0] * set * long : 0;
  const boxed = b === 0 && l.FPDFText_GetLooseCharBox(t, i, m);
  const [left, , right] = boxed ? floats(l, m) : [0, 0, 0];
  return {
    size: scale > 0 ? set * scale : set,
    along: long > 0 ? [a / long, b / long] : [1, 0],
    width,
    box: right - left,
  };
}
