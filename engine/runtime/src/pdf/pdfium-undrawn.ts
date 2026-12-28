// The letters of a page that a drawing of it lacks, run inside PDFium's worker: those in a font that is not in the file
// and that nothing here stands in for. PDFium leaves their places blank and says nothing of it.
import type { WrappedPdfiumModule } from "@embedpdf/pdfium";
import type { Undrawn } from "@agentic-office/contracts";
import { float64 } from "./pdfium-direct.ts";
import { pagePixels, type PagePixels } from "./pdfium-draw.ts";
import { settingOf } from "./pdfium-glyph.ts";
import { displayMap } from "./pdfium-read.ts";

/** What prints something, but for the letters each font has for itself. */
const PRINTS = /(?!\p{Co})[\p{L}\p{N}\p{S}\p{P}]/u;
const LINE_END = 10;
/** The render modes that draw no letter: 3, and 7, which only clips. */
const HIDDEN: ReadonlySet<number> = new Set([3, 7]);
/** The long side of the drawing the letters' places are looked at in, in pixels. */
const LONG_SIDE = 1_200;
/** Where a letter of any script has ink, in ems from its origin: along its line, and up from it. */
const BODY = { from: 0.15, to: 0.6 };

/** A font's name as the file gives it, a character for each byte. */
export function fontName(l: WrappedPdfiumModule, font: number): string {
  const size = 512;
  const at = l.pdfium.wasmExports.malloc(size);
  try {
    const n = l.FPDFFont_GetBaseFontName(font, at, size);
    const { HEAPU8 } = l.pdfium as unknown as { readonly HEAPU8: Uint8Array };
    return String.fromCharCode(...HEAPU8.subarray(at, at + Math.max(0, Math.min(n, size) - 1)));
  } finally {
    l.pdfium.wasmExports.free(at);
  }
}

interface Suspect extends Undrawn {
  /** The corners of where its ink would be, on the display. */
  readonly corners: readonly (readonly [number, number])[];
}

/** Whether nothing at all is drawn where the letter would be: every pixel there has one colour. */
function blankAt({ bgrx, width, height, stride, scale }: PagePixels, { corners }: Suspect): boolean {
  const [xs, ys] = [corners.map(([x]) => x * scale), corners.map(([, y]) => y * scale)];
  const [x0, x1] = [Math.floor(Math.min(...xs)), Math.ceil(Math.max(...xs))];
  const [y0, y1] = [Math.floor(Math.min(...ys)), Math.ceil(Math.max(...ys))];
  if (x0 < 0 || y0 < 0 || x1 > width || y1 > height || x1 <= x0 || y1 <= y0) return false;
  const colour = (at: number): number => ((bgrx[at] ?? 0) << 16) | ((bgrx[at + 1] ?? 0) << 8) | (bgrx[at + 2] ?? 0);
  const first = colour(y0 * stride + x0 * 4);
  for (let py = y0; py < y1; py++) for (let px = x0; px < x1; px++) if (colour(py * stride + px * 4) !== first) return false;
  return true;
}

const TEXT_OBJECT = 1;
const FORM_OBJECT = 5;
/** Form XObjects in one another deeper than this are not looked into. */
const DEEP = 8;

/** Whether a page draws any text in a font that is not in the file, in the forms it draws too. */
function namesFont(l: WrappedPdfiumModule, page: number): boolean {
  const embedded = new Map<number, boolean>();
  const names = (obj: number, deep: number): boolean => {
    const type = l.FPDFPageObj_GetType(obj);
    if (type === FORM_OBJECT)
      return deep < DEEP && Array.from({ length: l.FPDFFormObj_CountObjects(obj) }, (_, i) => i).some((i) => names(l.FPDFFormObj_GetObject(obj, i), deep + 1));
    if (type !== TEXT_OBJECT) return false;
    const font = l.FPDFTextObj_GetFont(obj);
    if (font !== 0 && !embedded.has(font)) embedded.set(font, l.FPDFFont_GetIsEmbedded(font) !== 0);
    return embedded.get(font) === false;
  };
  for (let i = 0, count = l.FPDFPage_CountObjects(page); i < count; i++) if (names(l.FPDFPage_GetObject(page, i), 0)) return true;
  return false;
}

/** Such letters of an open page, in the order of its text. One whose place shows anything is left out. */
export function undrawn(l: WrappedPdfiumModule, page: number): Undrawn[] {
  if (!namesFont(l, page)) return [];
  const text = l.FPDFText_LoadPage(page);
  const map = displayMap(l, page);
  const at = l.pdfium.wasmExports.malloc(24);
  const fonts = new Map<number, { readonly name: string; readonly has: Map<number, boolean> } | null>();
  const suspects: Suspect[] = [];
  let line = 0;
  try {
    const count = l.FPDFText_CountChars(text);
    for (let i = 0; i < count; i++) {
      const code = l.FPDFText_GetUnicode(text, i);
      if (code === LINE_END) line++;
      if (code <= 0x20 || code > 0x10ffff || !PRINTS.test(String.fromCodePoint(code))) continue;
      const obj = l.FPDFText_GetTextObject(text, i);
      const font = obj === 0 ? 0 : l.FPDFTextObj_GetFont(obj);
      if (font === 0 || HIDDEN.has(l.FPDFTextObj_GetTextRenderMode(obj))) continue;
      let of = fonts.get(font);
      if (of === undefined) fonts.set(font, (of = l.FPDFFont_GetIsEmbedded(font) === 0 ? { name: fontName(l, font), has: new Map() } : null));
      if (of === null) continue;
      let has = of.has.get(code);
      if (has === undefined) of.has.set(code, (has = l.FPDFFont_GetGlyphPath(font, code, 10) !== 0));
      if (has || !l.FPDFText_GetCharOrigin(text, i, at, at + 8)) continue;
      const [x, y] = [float64(l, at), float64(l, at + 8)];
      const { size, along } = settingOf(l, text, i, at);
      const corners = [BODY.from, BODY.to].flatMap((a) =>
        [BODY.from, BODY.to].map((up) => map.point(x + size * (a * along[0] - up * along[1]), y + size * (a * along[1] + up * along[0]))),
      );
      suspects.push({ ch: String.fromCodePoint(code), font: of.name, line, corners });
    }
  } finally {
    l.pdfium.wasmExports.free(at);
    map.free();
    l.FPDFText_ClosePage(text);
  }
  if (suspects.length === 0) return [];
  const drawn = pagePixels(l, page, LONG_SIDE);
  return suspects.filter((s) => blankAt(drawn, s)).map(({ ch, font, line: on }) => ({ ch, font, line: on }));
}
