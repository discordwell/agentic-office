// Page images from PDFium inside its worker: the deck renderer's pages in a pixel box with the fonts they draw
// with, and EngineDoc.render's page or crop at a long side in pixels, each an RGB PNG. The worker runs in Node, whose
// own zlib packs a page's pixels several times faster than one in JavaScript.
import { crc32, deflateSync } from "node:zlib";
import type { WrappedPdfiumModule } from "@embedpdf/pdfium";
import type { Rect } from "@agentic-office/types";
import type { DrawJob, DrawReply } from "./pdfium-jobs.ts";
import { withPage, type OpenDoc } from "./pdfium-read.ts";

/** FPDF_ANNOT: draw the annotations' appearances too. */
const FPDF_ANNOT = 0x01;
/** FPDF_PAGEOBJ_TEXT. */
const TEXT_OBJECT = 1;

function chunk(type: string, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(12 + data.length);
  const v = new DataView(out.buffer);
  v.setUint32(0, data.length);
  for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i);
  out.set(data, 8);
  v.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)));
  return out;
}

/** How hard the PNG's pixels are packed: the least that packs a page of text or a form about as small as the usual 6. */
const LEVEL = 4;

/** An 8-bit RGB PNG of BGRx pixels with the given row stride. */
export function encodePng(
  bgrx: Uint8Array,
  width: number,
  height: number,
  stride: number,
  level: number = LEVEL,
): Uint8Array {
  const raw = new Uint8Array(height * (1 + width * 3));
  for (let y = 0; y < height; y++) {
    const row = y * (1 + width * 3);
    for (let x = 0; x < width; x++) {
      const from = y * stride + x * 4;
      const to = row + 1 + x * 3;
      raw[to] = bgrx[from + 2] ?? 0;
      raw[to + 1] = bgrx[from + 1] ?? 0;
      raw[to + 2] = bgrx[from] ?? 0;
    }
  }
  const header = new Uint8Array(13);
  const h = new DataView(header.buffer);
  h.setUint32(0, width);
  h.setUint32(4, height);
  header.set([8, 2, 0, 0, 0], 8);
  const parts = [
    new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk("IHDR", header),
    chunk("IDAT", deflateSync(raw, { level })),
    chunk("IEND", new Uint8Array(0)),
  ];
  const png = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) {
    png.set(p, at);
    at += p.length;
  }
  return png;
}

const heap = (l: WrappedPdfiumModule): Uint8Array =>
  (l.pdfium as unknown as { readonly HEAPU8: Uint8Array }).HEAPU8;

/** A white bitmap of the size, drawn by `draw`, as `use` reads its BGRx pixels and their row stride. */
function drawnOn<T>(
  l: WrappedPdfiumModule,
  width: number,
  height: number,
  draw: (bitmap: number) => void,
  use: (bgrx: Uint8Array, stride: number) => T,
): T {
  const bitmap = l.FPDFBitmap_Create(width, height, 0);
  try {
    l.FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xffffffff);
    draw(bitmap);
    const stride = l.FPDFBitmap_GetStride(bitmap);
    const at = l.FPDFBitmap_GetBuffer(bitmap);
    return use(heap(l).subarray(at, at + stride * height), stride);
  } finally {
    l.FPDFBitmap_Destroy(bitmap);
  }
}

/** A white bitmap of the size, drawn by `draw`, as a PNG. */
const bitmapPng = (l: WrappedPdfiumModule, width: number, height: number, draw: (bitmap: number) => void, level?: number): Uint8Array =>
  drawnOn(l, width, height, draw, (bgrx, stride) => encodePng(bgrx, width, height, stride, level));

/** What a page draws, without its notes, as pixels: four bytes each, blue, green, red and one unused. */
export interface PagePixels {
  readonly bgrx: Uint8Array;
  readonly width: number;
  readonly height: number;
  /** The bytes of a row. */
  readonly stride: number;
  /** Pixels a point. */
  readonly scale: number;
}

/** An open page drawn with its long side at `longSidePx`. */
export function pagePixels(l: WrappedPdfiumModule, page: number, longSidePx: number): PagePixels {
  const [pw, ph] = [l.FPDF_GetPageWidthF(page), l.FPDF_GetPageHeightF(page)];
  const scale = longSidePx / Math.max(pw, ph, 1);
  const [width, height] = [pw, ph].map((side) => Math.max(1, Math.round(side * scale))) as [number, number];
  const draw = (bitmap: number): void => {
    l.FPDF_RenderPageBitmap(bitmap, page, 0, 0, width, height, 0, 0);
  };
  return drawnOn(l, width, height, draw, (bgrx, stride) => ({ bgrx: bgrx.slice(), width, height, stride, scale }));
}

/** The page, or the crop of it, with its long side at `longSidePx`; the form's fields drawn by the form layer when asked, no notes when `bare`. */
export function renderPage(
  l: WrappedPdfiumModule,
  d: OpenDoc,
  index: number,
  o: { readonly longSidePx: number; readonly clip: Rect | null; readonly withForms: boolean; readonly bare?: boolean; readonly loose?: boolean },
): Uint8Array {
  return withPage(l, d, index, (page) => {
    const [pw, ph] = [l.FPDF_GetPageWidthF(page), l.FPDF_GetPageHeightF(page)];
    const clip = o.clip ?? { x0: 0, top: 0, x1: pw, bottom: ph };
    const scale = o.longSidePx / Math.max(clip.x1 - clip.x0, clip.bottom - clip.top, 1);
    const width = Math.max(1, Math.round((clip.x1 - clip.x0) * scale));
    const height = Math.max(1, Math.round((clip.bottom - clip.top) * scale));
    const place = [
      -Math.round(clip.x0 * scale),
      -Math.round(clip.top * scale),
      Math.round(pw * scale),
      Math.round(ph * scale),
    ] as const;
    if (o.withForms) l.FORM_OnAfterLoadPage(page, d.form);
    try {
      return bitmapPng(l, width, height, (bitmap) => {
        l.FPDF_RenderPageBitmap(bitmap, page, ...place, 0, o.bare === true ? 0 : FPDF_ANNOT);
        if (o.withForms) l.FPDF_FFLDraw(d.form, bitmap, page, ...place, 0, FPDF_ANNOT);
      }, o.loose === true ? 0 : LEVEL);
    } finally {
      if (o.withForms) l.FORM_OnBeforeClosePage(page, d.form);
    }
  });
}

/** The base names of the fonts the page's text objects draw with, as the PDF names them. */
function pageFonts(l: WrappedPdfiumModule, page: number): string[] {
  const names = new Set<string>();
  const size = 256;
  const buffer = l.pdfium.wasmExports.malloc(size);
  try {
    for (let i = 0; i < l.FPDFPage_CountObjects(page); i++) {
      const obj = l.FPDFPage_GetObject(page, i);
      if (l.FPDFPageObj_GetType(obj) !== TEXT_OBJECT) continue;
      const font = l.FPDFTextObj_GetFont(obj);
      if (font !== 0 && l.FPDFFont_GetBaseFontName(font, buffer, size) > 0)
        names.add(l.pdfium.UTF8ToString(buffer));
    }
  } finally {
    l.pdfium.wasmExports.free(buffer);
  }
  return [...names];
}

/** The deck renderer's job: each asked page inside the pixel box, keeping its shape. */
export function drawPages(l: WrappedPdfiumModule, job: DrawJob): DrawReply {
  const ptr = l.pdfium.wasmExports.malloc(job.pdf.length);
  heap(l).set(job.pdf, ptr);
  const doc = l.FPDF_LoadMemDocument(ptr, job.pdf.length, "");
  try {
    if (doc === 0)
      return { ok: false, detail: `PDFium did not load the PDF: error ${l.FPDF_GetLastError()}` };
    const count = l.FPDF_GetPageCount(doc);
    const pages = [];
    for (const index of job.pages) {
      if (index >= count)
        return { ok: false, detail: `the PDF of ${count} pages has no page ${index + 1}` };
      const page = l.FPDF_LoadPage(doc, index);
      if (page === 0) return { ok: false, detail: `PDFium could not load page ${index + 1}` };
      try {
        const fonts = pageFonts(l, page);
        const [pw, ph] = [l.FPDF_GetPageWidthF(page), l.FPDF_GetPageHeightF(page)];
        const scale = Math.min(job.maxWidth / pw, job.maxHeight / ph);
        const [width, height] = [Math.round(pw * scale), Math.round(ph * scale)];
        const png = bitmapPng(l, width, height, (bitmap) =>
          l.FPDF_RenderPageBitmap(bitmap, page, 0, 0, width, height, 0, FPDF_ANNOT),
        );
        pages.push({ page: index, png, width, height, fonts });
      } finally {
        l.FPDF_ClosePage(page);
      }
    }
    return { ok: true, pages };
  } finally {
    if (doc !== 0) l.FPDF_CloseDocument(doc);
    l.pdfium.wasmExports.free(ptr);
  }
}
