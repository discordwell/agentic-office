// A PDF version opened as a draft: the object layer, PDFium on the plain twin, readPdf with its form, and PDFium's
// own reading of each field. A version's anchors are kept in the sidecar beside it, never in the file: the first open
// mints them from the session's entropy, a later one binds the stored map, and a map that does not fit the version
// (one written outside the core) is dropped for fresh anchors, as a deck's is.
import type {
  DocSidecarStore,
  PackageRefusal,
  PdfEngine,
  PdfOpenRefusal,
} from "@agentic-office/contracts";
import type {
  AnchorMap,
  AnyAnchorEntry,
  Entropy,
  PdfAnchorEntry,
  VersionId,
} from "@agentic-office/types";
import {
  bindPdfAnchors,
  carryPdfAnchors,
  mintPdfAnchors,
  type PdfAnchorBook,
} from "../../core/anchors/index.ts";
import { AnchorMapMismatch } from "../../core/anchors/bind.ts";
import { readForm } from "../../core/pdf/form/index.ts";
import { openPdfFile, type ObjectDoc } from "../../core/pdf/objects/index.ts";
import { readPdf } from "../../core/pdf/read/index.ts";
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
  const opened = await openPdfFile(bytes, engine);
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

async function storedMap(
  sidecar: DocSidecarStore,
  version: VersionId,
): Promise<AnchorMap<PdfAnchorEntry> | null> {
  const stored: AnchorMap<AnyAnchorEntry> | undefined = await sidecar.anchorMap(version);
  if (stored === undefined || !stored.entries.every(isPdfEntry)) return null;
  return { entries: stored.entries.filter(isPdfEntry), retired: stored.retired };
}

/** A version the door holds, with the anchors the sidecar keeps for it, minted and stored at its first open. */
export async function openVersion(
  bytes: Uint8Array,
  version: VersionId,
  o: { readonly engine: PdfEngine; readonly sidecar: DocSidecarStore; readonly entropy: Entropy },
): Promise<DraftOpened> {
  const map = await storedMap(o.sidecar, version);
  if (map !== null)
    try {
      return await openWith(bytes, o.engine, bindPdfAnchors(map));
    } catch (e) {
      if (!(e instanceof AnchorMapMismatch)) throw e;
    }
  const r = await openWith(bytes, o.engine, mintPdfAnchors(o.entropy));
  if (r.ok) await o.sidecar.putAnchorMap(version, r.state.anchors);
  return r;
}

/**
 * A draft the core wrote, read again cold with its own anchors: what the effect guard and the reads see. A file a page
 * list wrote whole keeps the anchors of what it kept and draws new ones from `entropy` for what it brought in.
 */
export async function reopenDraft(
  next: PdfDraft,
  engine: PdfEngine,
  entropy: Entropy | null = null,
): Promise<DraftOpened> {
  try {
    const book =
      next.paged !== null && entropy !== null
        ? carryPdfAnchors(next.anchors, entropy)
        : bindPdfAnchors(next.anchors);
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
