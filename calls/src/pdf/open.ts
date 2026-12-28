// A PDF's bytes read into the engine's model of it, by PDFium in this thread: nothing is started, and nothing outlives
// the call.
import { PDF_ENCRYPTED_WORDS, type PdfEngine, type PdfOpenRefusal } from "@agentic-office/contracts";
import { pdfiumEngine, pdfiumHere } from "@agentic-office/runtime/pdf";
import type { ObjectDoc } from "@agentic-office/service/core/pdf/objects";
import type { PdfModel } from "@agentic-office/service/core/pdf/read";
import { readOnce, type PdfDraft } from "@agentic-office/service/session/pdf";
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
  /** What a session goes on from: the file as it was read, and the engine that read it. */
  readonly draft: PdfDraft;
  readonly engine: PdfEngine;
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

/** Which pages of a file are read, from 0, told by its objects; all of them where it says none. */
export type PagesOf = (doc: ObjectDoc) => ReadonlySet<number> | undefined;

/** PDFium in this thread, for one call. A page that is not of `only` is as one with nothing on it, and is not read. */
function engineHere(only: () => ReadonlySet<number> | undefined): PdfEngine {
  const engine = pdfiumEngine(pdfiumHere());
  const reads = (p: number): boolean => only()?.has(p) ?? true;
  return {
    ...engine,
    async open(bytes, deadlineMs) {
      const doc = await engine.open(bytes, deadlineMs);
      if ("refused" in doc) return doc;
      const { chars, objects, ahead, formFields } = doc;
      return {
        ...doc,
        chars: (p) => (reads(p) ? chars(p) : Promise.resolve([])),
        objects: (p) => (reads(p) ? objects(p) : Promise.resolve([])),
        ahead: (all) => ahead?.(all.filter(reads)),
        formFields: () => {
          const pages = only();
          return formFields(pages === undefined ? undefined : [...pages].filter((p) => p < doc.pageCount));
        },
      };
    },
  };
}

export const readOf = (draft: PdfDraft, engine: PdfEngine, unlocked = false): Read => ({ doc: draft.doc, model: draft.model, unlocked, draft, engine });

export async function opened(file: Uint8Array, pagesOf: PagesOf = () => undefined): Promise<Opened> {
  let pages: ReadonlySet<number> | undefined;
  const engine = engineHere(() => pages);
  const r = await readOnce(file, engine, (doc) => {
    pages = pagesOf(doc);
  });
  return r.ok ? { ok: true, read: readOf(r.state, engine, r.unlocked) } : { ok: false, refused: refusalOf(r.refusal) };
}
