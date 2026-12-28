// A PDF made ready to send: written anew with only what it still uses, so that no earlier state of it stays, without the
// notes on its pages and what it says of who made it. What it draws is not touched.
import type { ObjRef } from "@agentic-office/types";
import { dictOf, openObjects, PDF_NULL, pdfArray, pdfDict, refOf, type ObjectChange, type ObjectDoc, type PdfDict, type PdfValue } from "@agentic-office/service/core/pdf/objects";
import { infoOf } from "@agentic-office/service/core/pdf/pages";
import { reachable } from "@agentic-office/service/core/pdf/notes";
import { annotsOf, arrayAt, catalogOf, pageTree, readMeta, terminalFields, at } from "@agentic-office/service/core/pdf/read";
import { NOTES } from "../check/pdf.ts";
import type { Asked, Cleaned } from "./copy-office.ts";

async function opened(bytes: Uint8Array): Promise<ObjectDoc> {
  const r = await openObjects(bytes);
  if (!r.ok) throw new Error(`the copy does not read: ${r.refusal.reason}`);
  return r.doc;
}

/** The changes to a file's objects as they gather, each object's from what the one before left. */
class Edits {
  readonly #doc: ObjectDoc;
  readonly #now = new Map<ObjRef, PdfValue>();
  constructor(doc: ObjectDoc) {
    this.#doc = doc;
  }
  keys(ref: ObjRef | null, edit: (d: PdfDict) => PdfDict): void {
    const now = ref === null ? null : dictOf(this.#now.get(ref) ?? this.#doc.get(ref));
    if (ref !== null && now !== null) this.#now.set(ref, pdfDict([...edit(now)]));
  }
  set(ref: ObjRef, value: PdfValue): void {
    this.#now.set(ref, value);
  }
  all(): ObjectChange[] {
    return [...this.#now].map(([ref, value]) => ({ ref, value, why: "stamp" }));
  }
}
const less = (...names: readonly string[]) => (d: PdfDict): PdfDict => new Map([...d].filter(([k]) => !names.includes(k)));

/** The notes and marks that people put on its pages, with the windows they open in. */
function withoutNotes(doc: ObjectDoc, edits: Edits): void {
  const pages = pageTree(doc);
  // Another place that names one, as the marks for screen readers do, then names nothing.
  const goes = new Set(annotsOf(doc, pages).flatMap((a) => (NOTES.has(a.subtype) || a.subtype === "Popup" ? [a.ref] : [])));
  for (const ref of goes) edits.set(ref, PDF_NULL);
  for (const page of pages) {
    const own: PdfValue = { t: "dict", v: page.dict };
    const all = arrayAt(doc, own, "Annots");
    const left = all.filter((a) => !goes.has(refOf(a) as ObjRef));
    if (left.length < all.length) edits.keys(page.ref, (d) => new Map([...d, ["Annots", pdfArray(left)] as const]));
  }
}

/** Its title stays; who made it, with which program and when, what a second list of the same says, and what a program keeps for itself go. */
function withoutNames(doc: ObjectDoc, edits: Edits, { author, now }: Asked): void {
  const trailer = dictOf(doc.trailer);
  const info = refOf(trailer?.get("Info") ?? null);
  if (info !== null) edits.set(info, infoOf({ title: readMeta(doc).title, author, made: now }) ?? pdfDict([]));
  edits.keys(refOf(trailer?.get("Root") ?? null), less("Metadata", "PieceInfo"));
  for (const page of pageTree(doc)) if (page.dict.has("PieceInfo") || page.dict.has("Metadata")) edits.keys(page.ref, less("PieceInfo", "Metadata"));
}

/** What its signatures say, which holds for the bytes they were made on: their looks stay on the page. */
function withoutSignatures(doc: ObjectDoc, edits: Edits): boolean {
  const signed = terminalFields(doc).filter((f) => f.type === "Sig" && at(doc, { t: "ref", v: f.ref }, "V") !== null);
  if (signed.length === 0) return false;
  for (const f of signed) edits.keys(f.ref, less("V"));
  const root = refOf(dictOf(doc.trailer)?.get("Root") ?? null);
  edits.keys(root, less("Perms", "DSS"));
  const form = dictOf(catalogOf(doc))?.get("AcroForm") ?? null;
  if (form !== null && refOf(form) !== null) edits.keys(refOf(form), less("SigFlags"));
  else if (dictOf(form) !== null) edits.keys(root, (d) => new Map([...d, ["AcroForm", pdfDict([...less("SigFlags")(dictOf(form) ?? new Map())])] as const]));
  return true;
}

export async function cleanPdf(given: Uint8Array, asked: Asked): Promise<Cleaned> {
  const doc = await opened(given);
  const edits = new Edits(doc);
  if (!asked.keep.has("comments")) withoutNotes(doc, edits);
  const signed = withoutSignatures(doc, edits);
  if (!asked.keep.has("names")) withoutNames(doc, edits, asked);
  // What it still uses is known once the rest is out.
  const now = await opened(doc.rewrite(new Set(doc.refs()), edits.all()));
  return { bytes: now.rewrite(reachable(now), []), signed };
}
