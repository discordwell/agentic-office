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
import { measuredFonts, type DrawFont } from "../core/pdf/fill/fonts.ts";
import type { ObjectDoc } from "../core/pdf/objects/index.ts";
import { openPdf, shownDoc } from "../core/pdf/read/open.ts";
import { pageTree, type PageNode } from "../core/pdf/read/pages.ts";
import { drawnPage, linedPage, type DrawnPage, type LinedPage } from "./facts.ts";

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
  readonly bytes: Uint8Array;
  readonly objects: ObjectDoc;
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
  const opened = await openPdf(pdf.pdf, deps.engine);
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
      bytes: pdf.pdf,
      objects: opened.doc,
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

/** At most this many engines read a long file's pages side by side, one for each so many of its pages. */
const READERS = 4;
const PAGES_EACH = 12;

/** Every page of a file, and the fonts its drawing holds. */
export interface LinedFile {
  readonly pages: readonly LinedPage[];
  readonly fonts: readonly DrawFont[];
}

/**
 * Every page's visible lines, with none of its objects: a long file's pages are read by several engines at once, each
 * a program of its own. `engine`: the k-th of them, from 0; whoever makes them ends them.
 */
export async function linesOfPages(
  file: ConvertInput,
  deps: { readonly converter: OfficeConverter; readonly engine: (k: number) => PdfEngine },
  deadlineMs: number,
): Promise<Drawn<LinedFile>> {
  const opened = await openedPdf(file, { ...deps, engine: deps.engine(0) }, deadlineMs);
  if (!opened.ok) return opened;
  const { bytes, doc, nodes, objects } = opened.value;
  const count = Math.min(READERS, Math.ceil(nodes.length / PAGES_EACH));
  const beside = await Promise.all(
    Array.from({ length: Math.max(0, count - 1) }, (_, k) => deps.engine(k + 1).open(bytes, deadlineMs)),
  );
  const docs = [doc, ...beside.flatMap((d) => ("refused" in d ? [] : [shownDoc(objects, d)]))];
  try {
    const read = docs.map(async (d, k) => {
      const own: LinedPage[] = [];
      for (let i = k; i < nodes.length; i += docs.length) own.push(await linedPage(d, nodes[i] as PageNode, i));
      return own;
    });
    const pages = (await Promise.all(read)).flat();
    return {
      ok: true,
      value: { pages: pages.sort((a, b) => a.page - b.page), fonts: measuredFonts(objects, nodes) },
    };
  } finally {
    for (const d of docs) d.close();
  }
}

export interface DrawAsk {
  /** From 1; null: every page. */
  readonly pages: readonly number[] | null;
  readonly longSidePx: number;
  readonly goOn?: () => boolean;
  /** Every page's lines, where the caller reads them beside the drawing (linesOfPages); null: it could not. */
  readonly lined?: Promise<readonly Omit<PageImage, "png" | "width" | "height">[] | null>;
}

/**
 * Some or all pages as RenderedPages: each asked page's PNG with its text lines. Only the pages drawn are read, so a
 * long file costs only the pages asked, and the drawing stops before a page once `goOn` says no, with the pages drawn
 * so far. A page's characters take as long to read as its picture to draw, so no page is read twice.
 */
export async function renderPages(
  file: ConvertInput,
  ask: DrawAsk,
  deps: DrawDeps,
  deadlineMs: number,
): Promise<Drawn<RenderedPages>> {
  const opened = await openedPdf(file, deps, deadlineMs);
  if (!opened.ok) return opened;
  const o = opened.value;
  const goOn = ask.goOn ?? (() => true);
  const linesOf = (page: number): Promise<LinedPage> => linedPage(o.doc, o.nodes[page - 1] as PageNode, page - 1);
  try {
    const drawn: { readonly png: DrawnPng; readonly lined: LinedPage | null }[] = [];
    for (const page of ask.pages ?? o.nodes.map((_, i) => i + 1)) {
      if (o.nodes[page - 1] === undefined) continue;
      if (!goOn()) break;
      const lined = ask.lined === undefined ? await linesOf(page) : null;
      drawn.push({ png: await pngOf(o, page, ask.longSidePx), lined });
    }
    const beside = new Map((await ask.lined)?.map((l) => [l.page, l]));
    const pages: PageImage[] = [];
    for (const { png, lined } of drawn) {
      const known = lined ?? beside.get(png.page);
      if (known === undefined && !goOn()) break;
      pages.push({ ...(known ?? (await linesOf(png.page))), ...png });
    }
    return { ok: true, value: { pageCount: o.nodes.length, pages, engine: o.engine } };
  } finally {
    o.doc.close();
  }
}
