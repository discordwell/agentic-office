// What a file keeps of what we changed again. Each turn appends one revision, so a note or a field value of ours that
// a later turn changes stays readable in the revision that wrote it, such as a dropped note or a replaced schedule.
// On a file no signature covers, each save starts again from the revision before the run of revisions of ours at the
// file's end and writes what they changed, at its latest, in one update: the file is what came in plus one update of
// ours. A save that replaces or removes a value or a note writes the file whole instead (wholeOf), since a revision
// another tool added after ours would keep the earlier text; a box a fit changed is written there as the form sets it,
// then as drawn in one update of ours, so a later save starts a value from what the form sets (read/form-own.ts) and
// neither part holds earlier text. A revision of ours starts with our mark
// (objects/append.ts), or, written before the mark, holds nothing but our notes. A signed file keeps every revision,
// whose history is what its signature covers.
import type { ObjRef } from "@agentic-office/types";
import {
  bytesOf,
  daSize,
  dictOf,
  keyOf,
  MULTILINE,
  nameOf,
  NO_FORM,
  numOf,
  openObjects,
  ourRevision,
  pdfArray,
  pdfNum,
  pdfStr,
  refOf,
  refParts,
  sameBox,
  sameValue,
  withDaSize,
  withKey,
  type FormOwn,
  type ObjectChange,
  type ObjectDoc,
  type PdfDict,
  type PdfValue,
} from "../objects/index.ts";
import { at, boxOf, OURS, textString } from "../read/index.ts";

const NOTE_KINDS = new Set(["Text", "FreeText"]);

const nmOf = (v: PdfValue | null): string | null => {
  const nm = keyOf(v, "NM");
  return nm?.t === "str" ? textString(nm.v) : null;
};
const isOurNote = (v: PdfValue | null): boolean =>
  NOTE_KINDS.has(nameOf(keyOf(v, "Subtype")) ?? "") && (nmOf(v)?.startsWith(OURS) ?? false);

/** The objects revision `i` of a file writes, read from the file cut after that revision. */
async function writtenIn(doc: ObjectDoc, i: number): Promise<ObjectDoc | null> {
  const span = doc.revisions[i];
  if (span === undefined) return null;
  const r = await openObjects(doc.bytes.subarray(0, span.end));
  return r.ok ? r.doc : null;
}

const own = (d: ObjectDoc): ObjRef[] => {
  const last = d.revisions.length - 1;
  return d.refs().filter((ref) => d.revisionOf(ref) === last);
};

/** The refs an annotation names that belong to it: its popup and its appearance streams. */
function partsOf(v: PdfValue | null): ObjRef[] {
  const ap = dictOf(keyOf(v, "AP"));
  const streams = [...(ap?.values() ?? [])].flatMap((x) => {
    const one = refOf(x);
    return one !== null ? [one] : [...(dictOf(x)?.values() ?? [])].flatMap((y) => refOf(y) ?? []);
  });
  const popup = refOf(keyOf(v, "Popup"));
  return [...streams, ...(popup === null ? [] : [popup])];
}

/** Whether every object `d`'s last revision writes is a note of ours, its parts, a page's /Annots, or the section. */
function onlyOurNotes(d: ObjectDoc, before: ObjectDoc): boolean {
  const refs = own(d);
  const parts = new Set(refs.flatMap((ref) => (isOurNote(d.get(ref)) ? partsOf(d.get(ref)) : [])));
  return refs.every((ref) => {
    const v = d.get(ref);
    if (isOurNote(v) || parts.has(ref)) return true;
    const type = nameOf(keyOf(v, "Type"));
    if (type === "XRef") return true;
    if (v?.t === "array") return true;
    if (type !== "Page") return false;
    const was = dictOf(before.get(ref));
    const now = dictOf(v);
    if (was === null || now === null) return false;
    const keys = new Set([...was.keys(), ...now.keys()]);
    return [...keys].every((k) => {
      const [a, b] = [was.get(k), now.get(k)];
      return k === "Annots" || (a !== undefined && b !== undefined && sameValue(a, b));
    });
  });
}

/** Whether revision `i` is ours: marked, or, written before the mark, holding nothing but our notes. */
async function ours(doc: ObjectDoc, i: number, before: ObjectDoc): Promise<boolean> {
  if (ourRevision(doc, i)) return true;
  const d = await writtenIn(doc, i);
  return d !== null && onlyOurNotes(d, before);
}

/** Every object the trailer's /Root and /Info reach: what the file still uses; `past`: but by way of this one. */
export function reachable(doc: ObjectDoc, past?: ObjRef): Set<ObjRef> {
  const seen = new Set<ObjRef>(past === undefined ? [] : [past]);
  const stack: PdfValue[] = [doc.trailer];
  for (let v = stack.pop(); v !== undefined; v = stack.pop()) {
    if (v.t === "ref") {
      if (seen.has(v.v)) continue;
      seen.add(v.v);
      const got = doc.get(v.v);
      if (got !== null) stack.push(got);
    } else if (v.t === "array") stack.push(...v.v);
    else if (v.t === "dict") stack.push(...v.v.values());
    else if (v.t === "stream") stack.push(...v.v.dict.values());
  }
  return seen;
}

/**
 * The file's bytes from the revision before the run of revisions of ours at its end, with what those revisions wrote
 * that the file still uses, at its latest, in one update: what came in plus one update of ours. Null when the file is
 * signed or the run is this save's revision alone. Without this, a replaced field value stays readable in the earlier
 * revision of ours that wrote it.
 */
export async function foldedOurs(doc: ObjectDoc, signed: boolean): Promise<Uint8Array | null> {
  if (signed) return null;
  let from = doc.revisions.length;
  let base: ObjectDoc | null = null;
  for (let i = doc.revisions.length - 1; i >= 1; i--) {
    const before = await writtenIn(doc, i - 1);
    if (before === null || !(await ours(doc, i, before))) break;
    [from, base] = [i, before];
  }
  if (base === null || doc.revisions.length - from < 2) return null;
  const live = reachable(doc);
  const run = new Set<ObjRef>();
  for (let i = from; i < doc.revisions.length; i++) {
    const d = await writtenIn(doc, i);
    for (const ref of d === null ? [] : own(d)) if (live.has(ref)) run.add(ref);
  }
  const changes: ObjectChange[] = [...run].flatMap((ref) => {
    const value = doc.get(ref);
    const xref = nameOf(keyOf(value, "Type")) === "XRef";
    return value === null || xref ? [] : [{ ref, value, why: "note" as const }];
  });
  const fresh = new Set(
    changes.flatMap((c) =>
      c.ref !== "new" && base.get(c.ref) === null ? [refParts(c.ref).num] : [],
    ),
  );
  return base.append(changes, fresh).bytes;
}

/** Two values of one object read the same; a stream's /Length aside, which a writer sets to its data as written. */
function sameObject(a: PdfValue | null, b: PdfValue | null): boolean {
  if (a === null || b === null) return a === b;
  if (a.t !== "stream" || b.t !== "stream") return sameValue(a, b);
  const bare = (d: PdfDict): PdfValue => ({
    t: "dict",
    v: new Map([...d].filter(([k]) => k !== "Length")),
  });
  return (
    sameValue(bare(a.v.dict), bare(b.v.dict)) &&
    sameValue({ t: "str", v: a.v.raw }, { t: "str", v: b.v.raw })
  );
}

/** A widget or field a fit changed from what the form sets it: as drawn, and as the form has it. */
interface Fitted {
  readonly ref: ObjRef;
  readonly drawn: PdfValue;
  readonly atForm: PdfValue;
}

/** `v`, the object `ref`, with its own /DA at the size the form sets it. */
function sizedBack(v: PdfValue, ref: ObjRef, form: FormOwn): PdfValue {
  const size = form.sizes.get(ref);
  const da = bytesOf(keyOf(v, "DA"));
  const now = da === null ? null : daSize(String.fromCharCode(...da));
  if (da === null || size === undefined || now === null || Math.abs(now - size) < 1e-6) return v;
  const back = withDaSize(da, size);
  return back === null ? v : withKey(v, "DA", pdfStr(back));
}

/** `v`, the object `ref`, on one line again where a fit set it to wrap: its own /Ff as the form sets it. */
function flaggedBack(doc: ObjectDoc, v: PdfValue, ref: ObjRef, form: FormOwn): PdfValue {
  const flags = form.flags.get(ref);
  const now = numOf(at(doc, v, "Ff")) ?? 0;
  if (flags === undefined || (now & MULTILINE) === 0 || (flags.all & MULTILINE) !== 0) return v;
  return withKey(v, "Ff", flags.own === null && flags.all === 0 ? null : pdfNum(flags.all));
}

/** `v`, the object `ref`, with its /Rect as the form sets it. */
function boxedBack(doc: ObjectDoc, v: PdfValue, ref: ObjRef, form: FormOwn): PdfValue {
  const box = form.boxes.get(ref);
  const now = boxOf(doc, at(doc, v, "Rect"));
  if (box === undefined || now === null || sameBox(box, now)) return v;
  return withKey(v, "Rect", pdfArray(box.map(pdfNum)));
}

/** Each widget and field of `keep` a fit changed from what the form sets it (`form`). */
function fittedOf(doc: ObjectDoc, keep: ReadonlySet<ObjRef>, form: FormOwn): Fitted[] {
  const refs = new Set([...form.sizes.keys(), ...form.flags.keys(), ...form.boxes.keys()]);
  return [...refs].flatMap((ref) => {
    const drawn = keep.has(ref) ? doc.get(ref) : null;
    if (drawn === null) return [];
    const sized = sizedBack(drawn, ref, form);
    const atForm = boxedBack(doc, flaggedBack(doc, sized, ref, form), ref, form);
    return atForm === drawn ? [] : [{ ref, drawn, atForm }];
  });
}

/** `whole` followed by one update of ours that writes each object of `fitted` as drawn; `whole` when there are none. */
async function drawnAfter(
  whole: Uint8Array,
  fitted: readonly Fitted[],
): Promise<Uint8Array | null> {
  if (fitted.length === 0) return whole;
  const r = await openObjects(whole);
  if (!r.ok) return null;
  return r.doc.append(fitted.map((f) => ({ ref: f.ref, value: f.drawn, why: "fill" }))).bytes;
}

/**
 * The file written whole: every object its trailer still reaches, at its latest, under its own number, with no earlier
 * revision, an encrypted file sealed with its own key, so nothing an update replaced or removed stays in it. A box a
 * fit changed from what the form sets it (`form`, read/form-own.ts) is written as the form has it, then as drawn in one
 * update of ours, so a later save still reads the form's own in the revision before ours; with none, the file is one
 * revision. Null when the bytes written do not read back with each object and the trailer as they were.
 */
export async function wholeOf(
  doc: ObjectDoc,
  form: FormOwn = NO_FORM,
): Promise<Uint8Array | null> {
  const keep = reachable(doc);
  const fitted = fittedOf(doc, keep, form);
  const atForm = fitted.map((f) => ({ ref: f.ref, value: f.atForm, why: "fill" as const }));
  const bytes = await drawnAfter(doc.rewrite(keep, atForm), fitted);
  if (bytes === null) return null;
  const r = await openObjects(bytes);
  if (!r.ok) return null;
  const trailer = ["Root", "Info", "ID", "Encrypt"].every((k) => {
    const [a, b] = [keyOf(doc.trailer, k), keyOf(r.doc.trailer, k)];
    return a === null ? b === null : b !== null && sameValue(a, b);
  });
  return trailer && [...keep].every((ref) => sameObject(doc.get(ref), r.doc.get(ref)))
    ? bytes
    : null;
}

/**
 * `doc`, a file a page list wrote whole from files whose forms set its boxes `form`, with each box a fit changed written
 * as its form has it and then as drawn, as wholeOf writes them; `doc` itself where no fit changed one, or where that does not read
 * back.
 */
export async function fitsKept(doc: ObjectDoc, form: FormOwn): Promise<ObjectDoc> {
  if (fittedOf(doc, reachable(doc), form).length === 0) return doc;
  const bytes = await wholeOf(doc, form);
  const r = bytes === null ? null : await openObjects(bytes);
  return r?.ok === true ? r.doc : doc;
}

/** Of `refs`, those an earlier revision of ours wrote last: what an earlier save of ours put there stays readable. */
export function writtenByUs(doc: ObjectDoc, refs: readonly ObjRef[]): ObjRef[] {
  return refs.filter((ref) => {
    const i = doc.revisionOf(ref);
    return i >= 1 && ourRevision(doc, i);
  });
}
