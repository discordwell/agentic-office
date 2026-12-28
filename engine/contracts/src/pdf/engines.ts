// The two engine seams: PDFium in a warm worker of kernel/tools/src/worker-host, and PDF.js as the second reader in the
// same host, each behind a Promise and a deadline per call. engine/runtime/src/pdf/{pdfium,pdfjs}.ts implement them,
// and DocSessionDeps carries them as `pdfium` and `pdfjs`. Neither is ever handed an encrypted file.
import type { Rect } from "@agentic-office/types";

export interface PdfEngine {
  open(
    bytes: Uint8Array,
    deadlineMs: number,
  ): Promise<EngineDoc | { readonly refused: "malformed" | "deadline" | "engine_fault" }>;
  /** An encrypted file that opens without a password, in a cipher the core does not read, as a plain copy to be read and
   *  never written back, the objects under their numbers; null where it asks for a password. */
  unlocked?(bytes: Uint8Array, deadlineMs: number): Promise<Uint8Array | null>;
  /** From now on these draw the letters of the fonts they are lent for, in every document, in place of any lent before. */
  lend?(faces: readonly LentFace[], deadlineMs: number): Promise<void>;
}
/** A typeface of the machine that draws a font's letters where the file has the font's name alone. */
export interface LentFace {
  /** The font's name as the file gives it, a character for each byte. */
  readonly font: string;
  readonly file: Uint8Array;
  /** Where in the file the face starts: past its beginning in a collection. */
  readonly start: number;
}
/** A letter whose place in a page's drawing is blank, as its font is not in the file and nothing stands in for it. */
export interface Undrawn {
  readonly ch: string;
  /** The font's name as the file gives it, a character for each byte. */
  readonly font: string;
  /** The line of the page it is on, counted from 0. */
  readonly line: number;
}
/** A page as it is shown: its size in points, turned as /Rotate says, and that turn. */
export interface ShownPage {
  readonly w: number;
  readonly h: number;
  readonly rotate: number;
}
/** A page's visible lines, in the order its file draws them: their words, and each one's foot and top as a share of the page's height. */
export interface PageLines {
  readonly lines: readonly string[];
  readonly feet: readonly number[];
  readonly tops: readonly number[];
}
/** One open document in PDFium. Pages are 0-based here, as PDFium counts them. */
export interface EngineDoc {
  readonly pageCount: number;
  /**
   * PDFium's characters, the ones it generates between words and lines (mode -1, obj -1) included, those it generates
   * inside a word left out. obj: the page-order index of
   * the object that draws it, the form XObject's for text inside one. size: points as drawn, the text matrix applied.
   * mode: the text render mode (3: invisible).
   * color and alpha: the fill. angle: degrees in user space. origin: the glyph origin, on the baseline. mcid: the
   * marked-content id, -1 for none; artifact: inside an /Artifact mark. layers: the layers (optional content
   * groups) whose marks hold it, given where one does, each by its /Name's bytes, a character a byte.
   */
  chars(page: number): Promise<
    readonly {
      readonly ch: string;
      readonly rect: Rect;
      readonly font: string;
      readonly size: number;
      readonly mode: number;
      readonly obj: number;
      readonly color: string;
      readonly alpha: number;
      readonly weight: number;
      readonly angle: number;
      readonly origin: { readonly x: number; readonly y: number };
      readonly mcid: number;
      readonly artifact: boolean;
      readonly layers?: readonly string[];
    }[]
  >;
  /**
   * In page order, with each one's index there, a path that fills several rectangles apart as one
   * of each: text kinds, covered text, and redaction. fill and
   * stroke: a path's colours, "#rrggbb", when it fills or strokes. px: an image's size in pixels.
   * outline: how much of each side of a stroked path's box its straight lines draw, 0 to 1,
   * whether a part of it with a curve closes, and line, that all of it lies on one line across or
   * down; none where the reader does not say. solid: false of a filled path that leaves part of its box open, as a
   * letter drawn by its outline does. layers: as a character's.
   */
  objects(page: number): Promise<
    readonly {
      readonly index: number;
      readonly kind: "text" | "image" | "path" | "shading" | "form";
      readonly rect: Rect;
      readonly fill: string | null;
      readonly stroke: string | null;
      readonly opaque: boolean;
      readonly px: { readonly w: number; readonly h: number } | null;
      readonly outline?: {
        readonly sides: Readonly<Record<"top" | "right" | "bottom" | "left", number>>;
        readonly closedCurve: boolean;
        readonly line: "across" | "down" | null;
      };
      readonly solid?: false;
      readonly layers?: readonly string[];
    }[]
  >;
  /**
   * Says that the characters and the objects of these pages are asked next, in this order: a reader of a whole file has
   * them read while it works on the pages before. Without it each page is read when it is asked.
   */
  ahead?(pages: readonly number[]): void;
  /**
   * Each page is to be read for itself: what is a heading or a column on it is told by that page alone, so that it reads
   * the same whichever other pages are read. Without it the pages of a file tell it together.
   */
  readonly apart?: true;
  /** Whether a page, by the core's number, is left out: nobody asked for it, and it reads as one with nothing on it. */
  leaves?(page: number): boolean;
  /**
   * The page's visible lines, as the service's render/lined works them out of `chars`, worked out where the characters
   * are read, so that they need not be handed over. Without it, as where a layer is switched off, the caller asks `chars`.
   */
  lined?(page: number, shown: ShownPage): Promise<PageLines>;
  /** PDFium's own form layer: every field, or those that stand on `pages`, each of which it opens for it. */
  formFields(pages?: readonly number[]): Promise<
    readonly {
      readonly fullName: string;
      readonly kind: string;
      readonly value: string;
      readonly widgets: number;
    }[]
  >;
  annots(
    page: number,
  ): Promise<
    readonly { readonly kind: string; readonly rect: Rect; readonly contents: string | null }[]
  >;
  /** A PNG. `bare`: what the page itself draws, without its notes. `loose`: its pixels are not packed, as it is read at once and not kept. */
  render(
    page: number,
    o: { readonly longSidePx: number; readonly clip: Rect | null; readonly withForms: boolean; readonly bare?: boolean; readonly loose?: boolean },
  ): Promise<Uint8Array>;
  /**
   * Of each letter that what is drawn after it may hide, the share the page still shows, from 0 to 1; null where it has
   * no ink to tell by. Without it nothing under a box is known to show.
   */
  stillShown?(page: number, letters: readonly LetterUnder[]): Promise<readonly (number | null)[]>;
  /** The letters of a page that its drawing lacks, in the order of its text. */
  undrawn?(page: number): Promise<readonly Undrawn[]>;
  close(): void;
}
/** A letter, its box as `chars` gives it, and what is drawn over it, page objects by index: `obj` draws it, null for one of a scan's picture. */
export interface LetterUnder extends Pick<Awaited<ReturnType<EngineDoc["chars"]>>[number], "rect"> {
  readonly obj: number | null;
  readonly over: readonly number[];
  /** A mark's letter, which may be paler than words are: any ink of it tells. */
  readonly pale?: true;
}
/** A page's letters as the second reader finds them: all it would show, and those of them its font has no shape for. */
export interface SecondLetters {
  readonly text: string;
  readonly blank: string;
}
export interface SecondReader {
  read(
    bytes: Uint8Array,
    deadlineMs: number,
  ): Promise<{
    readonly fields: readonly { readonly fullName: string; readonly value: string }[];
    readonly annots: readonly {
      readonly page: number;
      readonly kind: string;
      readonly contents: string | null;
    }[];
    readonly pageCount: number;
    readonly rotations: readonly number[];
  }>;
  /** The letters of each of `pages`, 0-based, in the order given. */
  letters(bytes: Uint8Array, pages: readonly number[], deadlineMs: number): Promise<readonly SecondLetters[]>;
}
/** The engine of a host that serves no PDF: every open is refused, so no PDF is ever read. */
export const NO_PDFIUM: PdfEngine = { open: () => Promise.resolve({ refused: "engine_fault" }) };
/** The second reader of a host that serves no PDF: asking it is a host's bug. */
const readsNone = (): Promise<never> => Promise.reject(new Error("this host serves no PDF, so it reads none"));
export const NO_PDFJS: SecondReader = { read: readsNone, letters: readsNone };
/** Both engines of a host that serves no PDF, for a DocSessionDeps literal. */
export const NO_PDF_ENGINES: { readonly pdfium: PdfEngine; readonly pdfjs: SecondReader } = {
  pdfium: NO_PDFIUM,
  pdfjs: NO_PDFJS,
};

/** The PDFium functions the runtime calls. */
export const PDFIUM_CALLS: readonly string[] = [
  "FPDF_LoadMemDocument",
  "FPDF_GetPageCount",
  "FPDF_LoadPage",
  "FPDFText_LoadPage",
  "FPDFText_CountChars",
  "FPDFText_GetUnicode",
  "FPDFText_GetCharBox",
  "FPDFText_GetFontSize",
  "FPDFText_GetFontInfo",
  "FPDFText_GetFillColor",
  "FPDFText_GetTextObject",
  "FPDFTextObj_GetTextRenderMode",
  "FPDFPage_CountObjects",
  "FPDFPage_GetObject",
  "FPDFPageObj_GetType",
  "FPDFPageObj_GetBounds",
  "FPDFDOC_InitFormFillEnvironment",
  "FPDFPage_GetAnnotCount",
  "FPDFPage_GetAnnot",
  "FPDFAnnot_GetSubtype",
  "FPDFAnnot_GetFormFieldName",
  "FPDFAnnot_GetFormFieldType",
  "FPDFAnnot_GetFormFieldValue",
  "FPDFAnnot_GetFormFieldFlags",
  "FPDF_RenderPageBitmap",
  "FPDF_FFLDraw",
  "FORM_OnAfterLoadPage",
  "FORM_OnBeforeClosePage",
  "FPDFAnnot_GetRect",
  "FPDFAnnot_GetStringValue",
  "FPDFAnnot_IsChecked",
  "FPDFBitmap_Create",
  "FPDFBitmap_Destroy",
  "FPDFBitmap_FillRect",
  "FPDFBitmap_GetBuffer",
  "FPDFBitmap_GetStride",
  "FPDFDOC_ExitFormFillEnvironment",
  "FPDFFont_GetBaseFontName",
  "FPDFPage_CloseAnnot",
  "FPDFTextObj_GetFont",
  "FPDFText_ClosePage",
  "FPDF_CloseDocument",
  "FPDF_ClosePage",
  "FPDF_GetLastError",
  "FPDF_GetPageHeightF",
  "FPDF_GetPageWidthF",
  "FPDF_PageToDevice",
  "FPDFFormObj_CountObjects",
  "FPDFFormObj_GetObject",
  "FPDFImageObj_GetImagePixelSize",
  "FPDFPageObjMark_GetName",
  "FPDFPageObjMark_GetParamBlobValue",
  "FPDFPageObj_CountMarks",
  "FPDFPageObj_GetFillColor",
  "FPDFPageObj_GetMark",
  "FPDFPageObj_GetMarkedContentID",
  "FPDFPageObj_GetStrokeColor",
  "FPDFPageObj_HasTransparency",
  "FPDFPageObj_SetIsActive",
  "FPDFPath_GetDrawMode",
  "FPDFText_GetCharAngle",
  "FPDFText_GetCharOrigin",
  "FPDFText_GetFontWeight",
  "FPDFText_GetMatrix",
  "FPDF_SaveAsCopy",
  "PDFiumExt_OpenFileWriter",
  "PDFiumExt_GetFileWriterSize",
  "PDFiumExt_GetFileWriterData",
  "PDFiumExt_CloseFileWriter",
];
