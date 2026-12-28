// PDFium's functions that a page's reader calls for every character or every blank, called at the WebAssembly build itself,
// and the numbers they write read from its memory. The loader's own wrapper converts each argument by its type and
// collects them in lists first: numbers need none of it, and over a page of text it takes longer than PDFium does.
import type { WrappedPdfiumModule } from "@embedpdf/pdfium";

/** Those that answer a number, and those that answer whether they could, 0 or 1 in the build. */
const NUMBERS = [
  "FPDFText_GetTextObject",
  "FPDFText_GetUnicode",
  "FPDFText_CountChars",
  "FPDFText_GetFontInfo",
  "FPDFText_GetFontSize",
  "FPDFText_GetFontWeight",
  "FPDFText_GetCharAngle",
  "FPDFTextObj_GetFont",
  "FPDFTextObj_GetTextRenderMode",
] as const;
const WHETHER = [
  "FPDFText_GetCharBox",
  "FPDFText_GetCharOrigin",
  "FPDFText_GetLooseCharBox",
  "FPDFText_GetFillColor",
  "FPDFText_GetMatrix",
  "FPDFFont_GetGlyphWidth",
  "FPDF_PageToDevice",
] as const;

type Call = (...args: readonly number[]) => number;

/** The library with those functions called at the build. */
export function calledDirectly(l: WrappedPdfiumModule): WrappedPdfiumModule {
  const build = l.pdfium.wasmExports as unknown as Readonly<Record<string, Call>>;
  const call = (name: string): Call => {
    const f = build[name];
    if (f === undefined) throw new Error(`PDFium's build has no ${name}`);
    return f;
  };
  const whether = (name: string): ((...args: readonly number[]) => boolean) => {
    const f = call(name);
    return (...args) => f(...args) !== 0;
  };
  return {
    ...l,
    ...Object.fromEntries(NUMBERS.map((name) => [name, call(name)])),
    ...Object.fromEntries(WHETHER.map((name) => [name, whether(name)])),
  };
}

/** The build's memory as numbers of each kind. Asked anew at each read: the build replaces them when its memory grows. */
interface Memory {
  readonly HEAP32: Int32Array;
  readonly HEAPF32: Float32Array;
  readonly HEAPF64: Float64Array;
}
const memory = (l: WrappedPdfiumModule): Memory => l.pdfium as unknown as Memory;

/** The number PDFium wrote at an address, of the kind it wrote there. The loader's getValue asks its kind by name. */
export const int32 = (l: WrappedPdfiumModule, at: number): number => memory(l).HEAP32[at >> 2] ?? 0;
export const float32 = (l: WrappedPdfiumModule, at: number): number => memory(l).HEAPF32[at >> 2] ?? 0;
export const float64 = (l: WrappedPdfiumModule, at: number): number => memory(l).HEAPF64[at >> 3] ?? 0;
