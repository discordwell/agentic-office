// A PDF version opened as a draft: the object layer, PDFium on the plain twin, readPdf with its form, and PDFium's
// own reading of each field. A version's anchors are kept in the sidecar beside it, never in the file: the first open
// gives them by name, a later one binds the stored map, and a map that does not fit the version is dropped for anchors
// by name, as a deck's is.
import type {
  DocSidecarStore,
  PackageRefusal,
  PdfEngine,
  PdfOpenRefusal,
} from "@agentic-office/contracts";
import type {
  AnchorMap,
  AnyAnchorEntry,
  PdfAnchorEntry,
  VersionId,
} from "@agentic-office/types";
import {
  bindPdfAnchors,
  carryPdfAnchors,
  namedPdfAnchors,
  type PdfAnchorBook,
} from "../../core/anchors/index.ts";
import { AnchorMapMismatch } from "../../core/anchors/bind.ts";
import { readForm } from "../../core/pdf/form/index.ts";
import type { ObjectDoc, PdfOpened } from "../../core/pdf/objects/index.ts";
import { openPdf, openPdfToRead, readPdf } from "../../core/pdf/read/index.ts";
import type { PdfDraft } from "./types.ts";

export type DraftOpened =
  | { readonly ok: true; readonly state: PdfDraft }
  | { readonly ok: false; readonly refusal: PdfOpenRefusal };

/** A PDF's refusal at open in the kernel's terms, for a core_fault id or the door's error. */
export function asPackage(r: PdfOpenRefusal): PackageRefusal {
  if (r.reason === "encrypted")
    return { reason: "encrypted", detail: `${r.case}: ${r.handler} revision ${r.revision}` };
  if (r.reason === "too_large") return { reason: "too_large", detail: r.detail };
  return { reason: "unsupported_main_part", detail: `${r.reason}: ${r.detail}` };
}

/**
 * One read of the bytes with `book`; a book that does not fit throws AnchorMapMismatch. `earlier`: the file the bytes
 * were written from, whose page reads the pages the write left alone take over.
 */
export async function openWith(
  bytes: Uint8Array,
  engine: PdfEngine,
  book: PdfAnchorBook,
  earlier: ObjectDoc | null = null,
): Promise<DraftOpened> {
  return draftOf(await openPdf(bytes, engine), book, earlier);
}

/** An opened file read as a draft, and its engine's document closed. */
async function draftOf(opened: PdfOpened, book: PdfAnchorBook, earlier: ObjectDoc | null = null): Promise<DraftOpened> {
  if (!opened.ok) return opened;
  try {
    const model = await readPdf(opened, { anchors: book, form: readForm, earlier });
    const fields = await opened.engine.formFields();
    return {
      ok: true,
      state: {
        doc: opened.doc,
        model,
        anchors: book.map(),
        pdfium: new Map(fields.map((f) => [f.fullName, f.value])),
        origin: null,
        live: [],
        notes: [],
        effect: null,
        facts: null,
        folded: null,
        paged: null,
      },
    };
  } finally {
    opened.engine.close();
  }
}

const isPdfEntry = (e: AnyAnchorEntry): e is PdfAnchorEntry => e.format === "pdf";

/** A stored map as a PDF's, when every entry is one's. */
const pdfMap = (map: AnchorMap<AnyAnchorEntry> | undefined): AnchorMap<PdfAnchorEntry> | undefined =>
  map?.entries.every(isPdfEntry) === true
    ? { entries: map.entries.filter(isPdfEntry), retired: map.retired }
    : undefined;

/**
 * A file read by itself, its anchors given by name, as a session's first open of it reads it. `unlocked`: it is locked
 * with a cipher that is read and not written, and what is read is a plain copy of it (read/open.ts). `first` has the
 * file's objects before its pages are read, by which a caller may know which of them it needs.
 */
export async function readOnce(bytes: Uint8Array, engine: PdfEngine, first: (doc: ObjectDoc) => void = () => undefined): Promise<DraftOpened & { readonly unlocked: boolean }> {
  const { opened, unlocked } = await openPdfToRead(bytes, engine);
  if (opened.ok) first(opened.doc);
  return { ...(await draftOf(opened, namedPdfAnchors())), unlocked };
}

/** A version the door holds, with the anchors the sidecar keeps for it, given by name and stored at its first open. */
export async function openVersion(
  bytes: Uint8Array,
  version: VersionId,
  o: { readonly engine: PdfEngine; readonly sidecar: DocSidecarStore; readonly held?: PdfDraft | null },
): Promise<DraftOpened> {
  if (o.held?.doc.bytes === bytes) {
    await o.sidecar.putAnchorMap(version, o.held.anchors);
    return { ok: true, state: o.held };
  }
  const map = pdfMap(await o.sidecar.anchorMap(version));
  if (map !== undefined)
    try {
      return await openWith(bytes, o.engine, bindPdfAnchors(map));
    } catch (e) {
      if (!(e instanceof AnchorMapMismatch)) throw e;
    }
  const last = pdfMap(await o.sidecar.lastAnchors?.());
  const r = await openWith(bytes, o.engine, namedPdfAnchors(last));
  if (r.ok) await o.sidecar.putAnchorMap(version, r.state.anchors);
  return r;
}

/**
 * A draft the core wrote, read again cold with its own anchors: what the effect guard and the reads see. A file a page
 * list wrote whole, at its `first` read, keeps the anchors of what it kept and gets new ones for what it brought in.
 */
export async function reopenDraft(
  next: PdfDraft,
  engine: PdfEngine,
  first = false,
): Promise<DraftOpened> {
  try {
    const book =
      next.paged !== null && first ? carryPdfAnchors(next.anchors) : bindPdfAnchors(next.anchors);
    const r = await openWith(next.doc.bytes, engine, book, next.origin?.doc ?? null);
    if (!r.ok) return r;
    const whole = next.paged === null ? {} : { anchors: r.state.anchors, pdfium: r.state.pdfium };
    return {
      ok: true,
      state: { ...next, doc: r.state.doc, model: r.state.model, pdfium: next.pdfium, ...whole },
    };
  } catch (e) {
    if (!(e instanceof AnchorMapMismatch)) throw e;
    return {
      ok: false,
      refusal: { reason: "malformed", detail: `the anchors do not fit: ${e.message}` },
    };
  }
}
