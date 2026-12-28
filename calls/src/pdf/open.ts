// A PDF's bytes read into the engine's model of it, by PDFium in this thread: nothing is started, and nothing outlives
// the call.
import { PDF_ENCRYPTED_WORDS, type PdfEngine, type PdfOpenRefusal } from "@agentic-office/contracts";
import { pdfiumEngine, pdfiumHere } from "@agentic-office/runtime/pdf";
import { namedPdfAnchors } from "@agentic-office/service/core/anchors";
import { readForm } from "@agentic-office/service/core/pdf/form";
import type { ObjectDoc } from "@agentic-office/service/core/pdf/objects";
import { openPdfToRead, readPdf, type PdfModel } from "@agentic-office/service/core/pdf/read";
import type { Refusal } from "../types.ts";

/** A PDF may have up to a kilobyte of anything before its header. A package with one in it starts as a package does. */
export function isPdf(file: Uint8Array): boolean {
  const head = new TextDecoder("latin1").decode(file.subarray(0, 1024));
  return head.includes("%PDF-") && !head.startsWith("PK");
}

export interface Read {
  readonly doc: ObjectDoc;
  readonly model: PdfModel;
  /** The file is locked with a cipher that ao reads and does not write: `doc` is a plain copy of it. */
  readonly unlocked: boolean;
}
export type Opened = { readonly ok: true; readonly read: Read } | { readonly ok: false; readonly refused: Refusal };

export function refusalOf(r: PdfOpenRefusal): Refusal {
  const refused = (code: string, said: string): Refusal => ({ edit: null, code, said });
  // One in a cipher that the core does not read was tried with no password before it is refused (openPdfToRead).
  const asks = r.reason === "encrypted" && (r.case === "rc4" || r.case === "revision");
  if (r.reason === "encrypted") return refused("encrypted", `The file is encrypted: ${PDF_ENCRYPTED_WORDS[asks ? "user_password" : r.case]}.`);
  if (r.reason === "too_large") return refused("too_large", `The file is too large to read: ${r.detail}.`);
  return refused("file_unreadable", `The file does not read as a PDF: ${r.detail}.`);
}

/** The engine with nothing on any page but these, from 0: a page nobody asked for is not read. */
function onlyPages(engine: PdfEngine, pages: ReadonlySet<number>): PdfEngine {
  return {
    ...engine,
    async open(bytes, deadlineMs) {
      const doc = await engine.open(bytes, deadlineMs);
      if ("refused" in doc) return doc;
      return {
        ...doc,
        chars: (p) => (pages.has(p) ? doc.chars(p) : Promise.resolve([])),
        objects: (p) => (pages.has(p) ? doc.objects(p) : Promise.resolve([])),
        ahead: (all) => doc.ahead?.(all.filter((p) => pages.has(p))),
      };
    },
  };
}

export async function opened(file: Uint8Array, pages?: ReadonlySet<number>): Promise<Opened> {
  const here = pdfiumEngine(pdfiumHere());
  const engine = pages === undefined ? here : onlyPages(here, pages);
  const { opened: r, unlocked } = await openPdfToRead(file, engine);
  if (!r.ok) return { ok: false, refused: refusalOf(r.refusal) };
  try {
    return { ok: true, read: { doc: r.doc, model: await readPdf(r, { anchors: namedPdfAnchors(), form: readForm }), unlocked } };
  } finally {
    r.engine.close();
  }
}
