// A PDF made ready to send: written anew with only what it still uses, so that no earlier state of it stays, without the
// notes on its pages and what it says of who made it. What it draws is not touched.
import type { ObjRef } from "@agentic-office/types";
import { dictOf, openObjects, PDF_NULL, pdfArray, pdfDict, pdfStream, refOf, type ObjectChange, type ObjectDoc, type PdfDict, type PdfValue } from "@agentic-office/service/core/pdf/objects";
import { infoOf } from "@agentic-office/service/core/pdf/pages";
import { reachable } from "@agentic-office/service/core/pdf/notes";
import { arrayAt, at, catalogOf, nameAt, pageTree, readMeta, resolve, terminalFields, xmpOf } from "@agentic-office/service/core/pdf/read";
import { NOTES } from "../check/pdf.ts";
import { objectsOf, refusalOf } from "../pdf/open.ts";
import type { Note, Refusal } from "../types.ts";
import type { Asked, Cleaned } from "./copy-office.ts";

/** The changes to a file's objects as they gather, each object's from what the one before left. */
class Edits {
  readonly #doc: ObjectDoc;
  readonly #now = new Map<ObjRef, PdfValue>();
  /** What the file uses: the rest does not come along. */
  readonly refs: readonly ObjRef[];
  constructor(doc: ObjectDoc) {
    this.#doc = doc;
    this.refs = [...reachable(doc)].filter((ref) => doc.get(ref) !== null);
  }
  /** The entries of a dictionary, or of a stream's, whose data stay. */
  keys(ref: ObjRef | null, edit: (d: PdfDict) => PdfDict): void {
    const now = ref === null ? null : (this.#now.get(ref) ?? this.#doc.get(ref));
    if (ref === null || now === null) return;
    if (now.t === "dict") this.#now.set(ref, pdfDict([...edit(now.v)]));
    if (now.t === "stream") this.#now.set(ref, pdfStream(edit(now.v.dict), now.v.raw));
  }
  set(ref: ObjRef, value: PdfValue): void {
    this.#now.set(ref, value);
  }
  all(): ObjectChange[] {
    return [...this.#now].map(([ref, value]) => ({ ref, value, why: "stamp" }));
  }
}
const less = (...names: readonly string[]) => (d: PdfDict): PdfDict => new Map([...d].filter(([k]) => !names.includes(k)));

/** The notes and marks that people put on its pages, with the windows they open in, wherever something names them. */
function withoutNotes(doc: ObjectDoc, edits: Edits): void {
  const isNote = (v: PdfValue): boolean => {
    const kind = nameAt(doc, v, "Subtype") ?? "";
    return NOTES.has(kind) || kind === "Popup";
  };
  const goes = new Set(edits.refs.filter((ref) => isNote({ t: "ref", v: ref }) && (dictOf(doc.get(ref))?.has("Rect") === true || nameAt(doc, { t: "ref", v: ref }, "Type") === "Annot")));
  for (const page of pageTree(doc)) {
    // One in a page's list is a note whatever else it has.
    for (const a of arrayAt(doc, { t: "dict", v: page.dict }, "Annots")) if (refOf(a) !== null && isNote(a)) goes.add(refOf(a) as ObjRef);
    const all = arrayAt(doc, { t: "dict", v: page.dict }, "Annots");
    const left = all.filter((a) => !isNote(a));
    if (left.length < all.length) edits.keys(page.ref, (d) => new Map([...d, ["Annots", pdfArray(left)] as const]));
  }
  // What still names one, as a list of answers does, then names nothing.
  for (const ref of goes) if (doc.get(ref) !== null) edits.set(ref, PDF_NULL);
  // A mark for screen readers has the words of the note that it stands for.
  for (const ref of edits.refs) {
    const kids = at(doc, { t: "ref", v: ref }, "K");
    if (kids === null || nameAt(doc, { t: "ref", v: ref }, "S") === null) continue;
    const named = (kids.t === "array" ? kids.v : [kids]).some((k) => goes.has(refOf(dictOf(resolve(doc, k))?.get("Obj") ?? null) as ObjRef));
    if (named) edits.keys(ref, less("Alt", "ActualText", "E", "T"));
  }
}

/** Its title stays; who made it, with which program and when, what a second list of the same says, and what a program keeps for itself, a picture's and a page's too, go. */
function withoutNames(doc: ObjectDoc, edits: Edits, { author, now }: Asked): void {
  const info = refOf(dictOf(doc.trailer)?.get("Info") ?? null);
  // The trailer may name one that the file does not have.
  if (info !== null && doc.get(info) !== null) edits.set(info, infoOf({ title: readMeta(doc).title, author, made: now }) ?? pdfDict([]));
  const own = ["Metadata", "PieceInfo", "Thumb"];
  for (const ref of edits.refs) if (ref !== info && own.some((k) => dictOf(doc.get(ref))?.has(k) === true)) edits.keys(ref, less(...own));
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

export async function cleanPdf(given: Uint8Array, asked: Asked): Promise<Cleaned | Refusal> {
  const opened = await objectsOf(given);
  if (!opened.ok) return refusalOf(opened.refusal);
  const { doc } = opened;
  const edits = new Edits(doc);
  if (!asked.keep.has("comments")) withoutNotes(doc, edits);
  const signed = withoutSignatures(doc, edits);
  const notes: Note[] = [];
  if (!asked.keep.has("names")) {
    withoutNames(doc, edits, asked);
    if (/\bpdfaid:part\b/u.test(xmpOf(doc) ?? "")) notes.push({ code: "no_archive_file", line: null, said: "The copy is no PDF/A any more: what says that it is one also names who made it." });
  }
  // What it still uses is known once the rest is out.
  const again = await openObjects(doc.rewrite(new Set(edits.refs), edits.all()));
  // One whose objects have numbers in the millions is no file that a reader opens again.
  if (!again.ok) return { edit: null, code: again.refusal.reason === "too_large" ? "too_large" : "file_unreadable", said: "The file is too damaged to be written anew." };
  return { bytes: again.doc.rewrite(reachable(again.doc), []), signed, notes };
}
