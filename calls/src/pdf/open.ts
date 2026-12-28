// A PDF's bytes read into the engine's model of it, by PDFium in this thread: nothing is started, and nothing outlives
// the call.
import { PDF_ENCRYPTED_WORDS, type PdfEngine, type PdfOpenRefusal } from "@agentic-office/contracts";
import { pdfiumEngine, pdfiumHere } from "@agentic-office/runtime/pdf";
import type { ObjectDoc } from "@agentic-office/service/core/pdf/objects";
import type { PdfModel } from "@agentic-office/service/core/pdf/read";
import { keptReads } from "@agentic-office/service/core/pdf/read";
import { readObjects, readOnce, type ObjectsRead, type PdfDraft } from "@agentic-office/service/session/pdf";
import { openFile } from "../open.ts";
import type { Refusal } from "../types.ts";

export interface Read {
  readonly doc: ObjectDoc;
  readonly model: PdfModel;
  /** The file is locked with a cipher that ao reads and does not write: `doc` is a plain copy of it. */
  readonly unlocked: boolean;
  /** What a session goes on from: the file as it was read, and the engine that read it. */
  readonly draft: PdfDraft;
  readonly engine: Reader;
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

/** PDFium in this thread, for one call. */
export interface Reader extends PdfEngine {
  /** The pages that are read, from 0, of what it opens; all of them where it is not set. */
  only: ReadonlySet<number> | undefined;
}

export function engineHere(): Reader {
  const engine = pdfiumEngine(pdfiumHere());
  const reader: Reader = {
    ...engine,
    only: undefined,
    async open(bytes, deadlineMs) {
      const doc = await engine.open(bytes, deadlineMs);
      if ("refused" in doc) return doc;
      return {
        ...doc,
        apart: true,
        leaves: (p) => reader.only?.has(p) === false,
        formFields: () => doc.formFields(reader.only === undefined ? undefined : [...reader.only].filter((p) => p < doc.pageCount)),
      };
    },
  };
  return reader;
}

export const readOf = (draft: PdfDraft, engine: Reader, unlocked = false): Read => ({ doc: draft.doc, model: draft.model, unlocked, draft, engine });

/** A file's objects take about so many bytes each of its own, and a letter that is read so many. */
const [UNPACKED, LETTER] = [4, 300];

/** The objects of a file, held as long as the file is. */
export async function objectsOf(file: Uint8Array): Promise<ObjectsRead> {
  const open = openFile(file);
  return open.held("pdf objects", () => readObjects(open.bytes, engineHere()));
}

export async function opened(file: Uint8Array, pagesOf: PagesOf = () => undefined): Promise<Opened> {
  const objects = await objectsOf(file);
  if (!objects.ok) return { ok: false, refused: refusalOf(objects.refusal) };
  const engine = engineHere();
  engine.only = pagesOf(objects.doc);
  // A file may be broken in a way that ends PDFium.
  const r = await readOnce(objects.doc, engine).catch(() => null);
  if (r === null) return { ok: false, refused: refusalOf({ reason: "malformed", detail: "its pages cannot be read to the end" }) };
  if (!r.ok) return { ok: false, refused: refusalOf(r.refusal) };
  const letters = (keptReads(objects.doc) ?? []).reduce((n, p) => n + (p?.chars.length ?? 0), 0);
  openFile(file).weight = file.length * UNPACKED + letters * LETTER;
  return { ok: true, read: readOf(r.state, engine, objects.unlocked) };
}
