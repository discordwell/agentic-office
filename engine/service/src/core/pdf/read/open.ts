// A PDF opened for reading: the object layer's document, and PDFium's as the core's page numbers name it. Where the page
// tree lists a page twice a viewer counts it twice, as PDFium does, and the core once: without this every page after it
// would be read, drawn and marked as the one before. And without what stands on a layer that is switched off.
import { PDF_OPEN_LIMITS, type EngineDoc, type PdfEngine, type PdfOpenRefusal } from "@agentic-office/contracts";
import { openPdfFile, type ObjectDoc, type PdfOpened, type PdfOpenLimits } from "../objects/index.ts";
import { withoutLayersOff, type ShownDoc } from "./layers-off.ts";
import { pageListing } from "./pages.ts";

/** PDFium's document with each page of the core's by its own number. */
function byOwnPages(doc: ObjectDoc, engine: EngineDoc): EngineDoc {
  const { at, again } = pageListing(doc);
  if (again.length === 0) return engine;
  const place = (page: number): number => at[page] ?? page;
  return {
    pageCount: at.filter((p) => p < engine.pageCount).length,
    chars: (i) => engine.chars(place(i)),
    objects: (i) => engine.objects(place(i)),
    ahead: (pages) => engine.ahead?.(pages.map(place)),
    ...(engine.apart === undefined ? {} : { apart: engine.apart }),
    ...(engine.leaves === undefined ? {} : { leaves: engine.leaves }),
    formFields: () => engine.formFields(),
    annots: (i) => engine.annots(place(i)),
    render: (i, o) => engine.render(place(i), o),
    close: () => engine.close(),
  };
}

/** PDFium's document as the core reads it: each page by its own number, without what a switched-off layer holds. */
export const shownDoc = (doc: ObjectDoc, engine: EngineDoc): ShownDoc => withoutLayersOff(doc, byOwnPages(doc, engine));

/** PDFium's document of a file whose objects are read already; null where it does not open. */
export async function shownAgain(doc: ObjectDoc, engine: PdfEngine): Promise<ShownDoc | null> {
  const opened = await engine.open(doc.plain, PDF_OPEN_LIMITS.openMs);
  return "refused" in opened ? null : shownDoc(doc, opened);
}

/** The one way a PDF is opened to be read or drawn (objects/open.ts), its pages by the core's numbers. */
export async function openPdf(
  bytes: Uint8Array,
  engine: PdfEngine,
  limits?: PdfOpenLimits,
): Promise<PdfOpened> {
  const opened = await openPdfFile(bytes, engine, limits);
  return opened.ok ? { ...opened, engine: shownDoc(opened.doc, opened.engine) } : opened;
}

/** Whether a file refused so may open as the plain copy that PDFium makes of it. */
export const plainable = (r: PdfOpenRefusal): boolean => r.reason === "encrypted" && (r.case === "rc4" || r.case === "revision");

/**
 * A PDF opened to be read and not written: one locked against changes that asks nobody for a password opens too where its
 * cipher is one the core does not read (RC4, AES-256), as the plain copy PDFium makes of it. `unlocked` says so: its
 * bytes are not the file's, so no signature is held to them.
 */
export async function openPdfToRead(bytes: Uint8Array, engine: PdfEngine): Promise<{ readonly opened: PdfOpened; readonly unlocked: boolean }> {
  const opened = await openPdf(bytes, engine);
  const plain = !opened.ok && plainable(opened.refusal) ? ((await engine.unlocked?.(bytes, PDF_OPEN_LIMITS.openMs)) ?? null) : null;
  return plain === null ? { opened, unlocked: false } : { opened: await openPdf(plain, engine), unlocked: true };
}
