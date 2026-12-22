// renderPages: an office file converted to a PDF by the host's converter, then drawn by the PdfEngine, the one
// PDFium loader; a PDF skips the conversion. openDrawing reads every page's facts (facts.ts) and draws a PNG of a
// page asked while the drawing is open; renderPages reads and draws only the pages it draws.
import type {
  ConvertInput,
  OfficeConverter,
  PageImage,
  RenderedPages,
  RenderEngine,
  RenderRefusal,
} from "@agentic-office/contracts/render";
import type { EngineDoc, PdfEngine } from "@agentic-office/contracts";
import { openPdfFile } from "../core/pdf/objects/index.ts";
import { pageTree, type PageNode } from "../core/pdf/read/pages.ts";
import { drawnPage, type DrawnPage } from "./facts.ts";

export interface DrawDeps {
  readonly converter: OfficeConverter;
  readonly engine: PdfEngine;
}

export interface DrawnPng {
  readonly page: number;
  readonly png: Uint8Array;
  readonly width: number;
  readonly height: number;
}

/** A file's drawn pages, open in the engine until closed. */
export interface Drawing {
  readonly pageCount: number;
  readonly pages: readonly DrawnPage[];
  readonly engine: RenderEngine;
  /** Page `page`, from 1, as a PNG whose long side is `longSidePx`. */
  image(page: number, longSidePx: number): Promise<DrawnPng>;
  close(): void;
}

export type Drawn<T> =
  | { readonly ok: true; readonly value: T }
  | { readonly ok: false; readonly refusal: RenderRefusal };

const isPdfName = (name: string): boolean => /\.pdf$/iu.test(name);

/** A PNG's size, from its IHDR chunk. */
function pngSize(png: Uint8Array): { width: number; height: number } {
  const view = new DataView(png.buffer, png.byteOffset, png.byteLength);
  return { width: view.getUint32(16), height: view.getUint32(20) };
}

interface OpenedPdf {
  readonly doc: EngineDoc;
  readonly nodes: readonly PageNode[];
  readonly engine: RenderEngine;
  /** A PDF given as one is drawn with its form's fields, as a viewer shows them: PDFium's render leaves out widgets. */
  readonly withForms: boolean;
}

/** The file as a PDF open in the engine, converted unless it is one, with its pages' nodes. */
async function openedPdf(
  file: ConvertInput,
  deps: DrawDeps,
  deadlineMs: number,
): Promise<Drawn<OpenedPdf>> {
  const isPdf = isPdfName(file.name);
  const pdf = isPdf
    ? { ok: true as const, pdf: file.bytes }
    : await deps.converter.convert(file, "pdf", deadlineMs);
  if (!pdf.ok) return pdf;
  const opened = await openPdfFile(pdf.pdf, deps.engine);
  if (!opened.ok) {
    const { refusal } = opened;
    const why = refusal.reason === "encrypted" ? "it is encrypted" : refusal.detail;
    const code = refusal.reason === "engine_deadline" ? "deadline" : "load_failed";
    return { ok: false, refusal: { code, detail: `the PDF did not open: ${why}` } };
  }
  const doc = opened.engine;
  return {
    ok: true,
    value: {
      doc,
      nodes: pageTree(opened.doc).slice(0, doc.pageCount),
      engine: { image: isPdf ? null : "office conversion", rasterizer: "PDFium" },
      withForms: isPdf,
    },
  };
}

/** Page `page`, from 1, as a PNG whose long side is `longSidePx`. */
async function pngOf(o: OpenedPdf, page: number, longSidePx: number): Promise<DrawnPng> {
  const png = await o.doc.render(page - 1, { longSidePx, clip: null, withForms: o.withForms });
  return { page, png, ...pngSize(png) };
}

export async function openDrawing(
  file: ConvertInput,
  deps: DrawDeps,
  deadlineMs: number,
): Promise<Drawn<Drawing>> {
  const opened = await openedPdf(file, deps, deadlineMs);
  if (!opened.ok) return opened;
  const o = opened.value;
  const { doc } = o;
  try {
    const pages: DrawnPage[] = [];
    for (const [i, node] of o.nodes.entries()) pages.push(await drawnPage(doc, node, i));
    const value: Drawing = {
      pageCount: pages.length,
      pages,
      engine: o.engine,
      image: (page, longSidePx) => pngOf(o, page, longSidePx),
      close: () => doc.close(),
    };
    return { ok: true, value };
  } catch (error) {
    doc.close();
    throw error;
  }
}

/**
 * Some or all pages as RenderedPages: each asked page's PNG with its text lines. Only the pages drawn are read, so a
 * long file costs only the pages asked, and the drawing stops before a page once `goOn` says no, with the pages drawn
 * so far.
 */
export async function renderPages(
  file: ConvertInput,
  ask: {
    readonly pages: readonly number[] | null;
    readonly longSidePx: number;
    readonly goOn?: () => boolean;
  },
  deps: DrawDeps,
  deadlineMs: number,
): Promise<Drawn<RenderedPages>> {
  const opened = await openedPdf(file, deps, deadlineMs);
  if (!opened.ok) return opened;
  const o = opened.value;
  try {
    const pages: PageImage[] = [];
    for (const page of ask.pages ?? o.nodes.map((_, i) => i + 1)) {
      const node = o.nodes[page - 1];
      if (node === undefined) continue;
      if (ask.goOn?.() === false) break;
      const facts = await drawnPage(o.doc, node, page - 1);
      const img = await pngOf(o, page, ask.longSidePx);
      pages.push({
        ...img,
        lines: facts.lines.map((l) => l.text),
        feet: facts.lines.map((l) => l.rect.bottom / facts.h),
        tops: facts.lines.map((l) => l.rect.top / facts.h),
      });
    }
    return { ok: true, value: { pageCount: o.nodes.length, pages, engine: o.engine } };
  } finally {
    o.doc.close();
  }
}
