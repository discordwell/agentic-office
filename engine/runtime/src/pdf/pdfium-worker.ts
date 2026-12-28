// PDFium's WebAssembly build (@embedpdf/pdfium 2.15.1) in a worker of kernel/tools' worker host: the module the one
// loader (pdfium.ts) starts. It keeps documents open between calls, each with its form-fill environment, so a page
// read is one call; the host ends the worker past a call's deadline, and every document goes with it.
import { pageLines } from "@agentic-office/service/render/lined";
import { serveWorker } from "@agentic-office/tools/worker-host";
import { init, type WrappedPdfiumModule } from "@embedpdf/pdfium";
import { calledDirectly } from "./pdfium-direct.ts";
import { drawPages, renderPage } from "./pdfium-draw.ts";
import type { PageAnswer, PdfiumJob, PdfiumReply } from "./pdfium-jobs.ts";
import { annots, chars, fields, objects, withPage, type OpenDoc } from "./pdfium-read.ts";
import { stillShown } from "./pdfium-shown.ts";

let lib: WrappedPdfiumModule | null = null;
const docs = new Map<number, OpenDoc>();
/** sizeof(FPDF_FORMFILLINFO) is under this on wasm32; zeroed, every callback is absent, which PDFium checks for. */
const FORM_INFO_BYTES = 256;

export async function start(files: readonly Uint8Array[]): Promise<void> {
  const [wasm] = files;
  if (wasm === undefined) throw new Error("PDFium's worker needs its WebAssembly file");
  lib = calledDirectly(await init({ wasmBinary: wasm.slice().buffer }));
  lib.FPDF_InitLibrary();
}

const heap = (l: WrappedPdfiumModule): Uint8Array =>
  (l.pdfium as unknown as { readonly HEAPU8: Uint8Array }).HEAPU8;

function open(l: WrappedPdfiumModule, id: number, pdf: Uint8Array): PdfiumReply {
  const data = l.pdfium.wasmExports.malloc(pdf.length);
  heap(l).set(pdf, data);
  const doc = l.FPDF_LoadMemDocument(data, pdf.length, "");
  if (doc === 0) {
    const error = l.FPDF_GetLastError();
    l.pdfium.wasmExports.free(data);
    return { kind: "refused", error };
  }
  const info = l.pdfium.wasmExports.malloc(FORM_INFO_BYTES);
  heap(l).fill(0, info, info + FORM_INFO_BYTES);
  l.pdfium.setValue(info, 1, "i32");
  const form = l.FPDFDOC_InitFormFillEnvironment(doc, info);
  const opened = { doc, data, info, form, pageCount: l.FPDF_GetPageCount(doc) };
  docs.set(id, opened);
  return { kind: "opened", pageCount: opened.pageCount };
}

/** FPDF_REMOVE_SECURITY of fpdf_save.h: the copy is written without /Encrypt. */
const REMOVE_SECURITY = 3;

/** What PDFium writes of a document with the lock left out, or null where it does not. */
function plainCopy(l: WrappedPdfiumModule, doc: number): Uint8Array | null {
  const writer = l.PDFiumExt_OpenFileWriter();
  try {
    if (!l.FPDF_SaveAsCopy(doc, writer, REMOVE_SECURITY)) return null;
    const size = l.PDFiumExt_GetFileWriterSize(writer);
    const out = l.pdfium.wasmExports.malloc(size);
    l.PDFiumExt_GetFileWriterData(writer, out, size);
    const copy = heap(l).slice(out, out + size);
    l.pdfium.wasmExports.free(out);
    return copy;
  } finally {
    l.PDFiumExt_CloseFileWriter(writer);
  }
}

function unlock(l: WrappedPdfiumModule, pdf: Uint8Array): PdfiumReply {
  const data = l.pdfium.wasmExports.malloc(pdf.length);
  heap(l).set(pdf, data);
  const doc = l.FPDF_LoadMemDocument(data, pdf.length, "");
  const copy = doc === 0 ? null : plainCopy(l, doc);
  if (doc !== 0) l.FPDF_CloseDocument(doc);
  l.pdfium.wasmExports.free(data);
  return { kind: "unlocked", pdf: copy };
}

function close(l: WrappedPdfiumModule, id: number): PdfiumReply {
  const d = docs.get(id);
  if (d === undefined) return { kind: "closed" };
  docs.delete(id);
  if (d.form !== 0) l.FPDFDOC_ExitFormFillEnvironment(d.form);
  l.FPDF_CloseDocument(d.doc);
  l.pdfium.wasmExports.free(d.info);
  l.pdfium.wasmExports.free(d.data);
  return { kind: "closed" };
}

/** How long pages are read ahead in one call: past it the call answers with those it has. */
const AHEAD_MS = 250;

/** The first of `pages`, and those after it until the time is up. */
function pagesOf(l: WrappedPdfiumModule, d: OpenDoc, pages: readonly number[]): PageAnswer[] {
  const until = performance.now() + AHEAD_MS;
  const out: PageAnswer[] = [];
  for (const page of pages) {
    out.push(withPage(l, d, page, (p) => ({ chars: chars(l, p), objects: objects(l, p) })));
    if (performance.now() >= until) break;
  }
  return out;
}

/** The names of the functions the build exports. */
const exported = (l: WrappedPdfiumModule): string[] =>
  Object.keys(l).filter((k) => typeof (l as unknown as Record<string, unknown>)[k] === "function");

function onPage(
  l: WrappedPdfiumModule,
  job: Extract<PdfiumJob, { readonly page: number }>,
): PdfiumReply {
  const d = docs.get(job.id);
  if (d === undefined) return { kind: "gone" };
  if (!Number.isInteger(job.page) || job.page < 0 || job.page >= d.pageCount)
    return { kind: "no_page", page: job.page, pageCount: d.pageCount };
  switch (job.kind) {
    case "chars":
      return { kind: "chars", chars: withPage(l, d, job.page, (p) => chars(l, p)) };
    case "lined":
      return { kind: "lined", lines: pageLines(withPage(l, d, job.page, (p) => chars(l, p)), job.shown) };
    case "objects":
      return { kind: "objects", objects: withPage(l, d, job.page, (p) => objects(l, p)) };
    case "annots":
      return { kind: "annots", annots: withPage(l, d, job.page, (p) => annots(l, p)) };
    case "render":
      return { kind: "png", png: renderPage(l, d, job.page, job) };
    case "still_shown":
      return { kind: "shares", shares: withPage(l, d, job.page, (p) => stillShown(l, p, job.letters)) };
  }
}

export function handle(job: PdfiumJob): PdfiumReply {
  const l = lib;
  if (l === null) throw new Error("PDFium was not started");
  switch (job.kind) {
    case "draw":
      return { kind: "drawn", reply: drawPages(l, job) };
    case "open":
      return open(l, job.id, job.pdf);
    case "unlock":
      return unlock(l, job.pdf);
    case "close":
      return close(l, job.id);
    case "fields": {
      const d = docs.get(job.id);
      return d === undefined ? { kind: "gone" } : { kind: "fields", fields: fields(l, d) };
    }
    case "pages": {
      const d = docs.get(job.id);
      return d === undefined ? { kind: "gone" } : { kind: "pages", pages: pagesOf(l, d, job.pages) };
    }
    case "exports":
      return { kind: "exports", names: exported(l) };
    case "chars":
    case "lined":
    case "objects":
    case "annots":
    case "render":
    case "still_shown":
      return onPage(l, job);
  }
}

await serveWorker<PdfiumJob, PdfiumReply>({ start, handle });
