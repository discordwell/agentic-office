// Signatures and what each says it permits (ISO 32000-2 12.8): every signed signature field, then the usage-rights
// signature of /Perms /UR3. A certification's DocMDP /P, a FieldMDP lock from the signature's /Reference or its field's
// /Lock with the PDF 2.0 /P, and usage rights' /TransformParams are read as stored; the digest is checked.
import type { SignatureKind, SignatureModel } from "@agentic-office/contracts";
import type { ObjRef, SigKey } from "@agentic-office/types";
import {
  bytesOf,
  dictOf,
  refOf,
  refParts,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import type { TerminalField } from "../read/model.ts";
import {
  arrayAt,
  at,
  catalogOf,
  dictAt,
  nameAt,
  numAt,
  numbers,
  pdfDate,
  resolve,
  textAt,
  textString,
} from "../read/values.ts";
import { checkDigest } from "./digest.ts";

type Lock = NonNullable<SignatureModel["lock"]>;

const pOf = (n: number | null): 1 | 2 | 3 | null => (n === 1 || n === 2 || n === 3 ? n : null);

const names = (doc: ObjectDoc, value: PdfValue | null, key: string): string[] =>
  arrayAt(doc, value, key).flatMap((v) => {
    const x = resolve(doc, v);
    return x?.t === "name" ? [x.v] : [];
  });

function lockOf(doc: ObjectDoc, value: PdfValue | null): Lock | null {
  const action = nameAt(doc, value, "Action");
  if (action !== "All" && action !== "Include" && action !== "Exclude") return null;
  const fields = arrayAt(doc, value, "Fields").flatMap((v) => {
    const x = resolve(doc, v);
    return x?.t === "str" ? [textString(x.v)] : [];
  });
  return { action, fields, p: pOf(numAt(doc, value, "P")) };
}

interface Transform {
  readonly method: string;
  readonly params: PdfValue | null;
}
const transforms = (doc: ObjectDoc, sig: PdfValue): Transform[] =>
  arrayAt(doc, sig, "Reference").flatMap((r) => {
    const method = nameAt(doc, r, "TransformMethod");
    return method === null ? [] : [{ method, params: at(doc, r, "TransformParams") }];
  });

/** Which revision the range ends in, 1-based, and whether it ends exactly at that revision's end. */
function coverage(doc: ObjectDoc, range: readonly number[]): SignatureModel["covers"] {
  const end = (range[2] ?? 0) + (range[3] ?? 0);
  const of = doc.revisions.length;
  const exact = doc.revisions.findIndex((r) => r.end === end);
  if (exact >= 0) return { revision: exact + 1, of, whole: true };
  const inside = doc.revisions.findIndex((r) => end > r.start && end <= r.end);
  return { revision: inside >= 0 ? inside + 1 : of, of, whole: false };
}

const asRange = (n: number[] | null): readonly [number, number, number, number] => {
  const [a = 0, b = 0, c = 0, d = 0] = n ?? [];
  return [a, b, c, d];
};

function kindOf(
  doc: ObjectDoc,
  sig: PdfValue,
  t: readonly Transform[],
  certified: boolean,
): SignatureKind {
  if (
    nameAt(doc, sig, "Type") === "DocTimeStamp" ||
    nameAt(doc, sig, "SubFilter") === "ETSI.RFC3161"
  )
    return "doc_timestamp";
  return certified || t.some((x) => x.method === "DocMDP") ? "certification" : "approval";
}

interface SigSource {
  readonly key: SigKey;
  readonly sig: PdfValue;
  readonly field: TerminalField | null;
  readonly certified: boolean;
}

/** The FieldMDP transform's lock, else the field's /Lock; its PDF 2.0 /P is the transform's, else the /Lock's. */
function lockFor(doc: ObjectDoc, s: SigSource, t: readonly Transform[]): Lock | null {
  const fieldLock =
    s.field === null ? null : lockOf(doc, at(doc, { t: "ref", v: s.field.ref }, "Lock"));
  const fieldmdp = t.find((x) => x.method === "FieldMDP");
  const transformLock = fieldmdp === undefined ? null : lockOf(doc, fieldmdp.params);
  if (transformLock === null) return fieldLock;
  return { ...transformLock, p: transformLock.p ?? fieldLock?.p ?? null };
}

function usageFor(doc: ObjectDoc, t: readonly Transform[]): SignatureModel["usage"] {
  const usage = t.find((x) => x.method === "UR3" || x.method === "UR");
  if (usage === undefined) return null;
  return {
    form: names(doc, usage.params, "Form"),
    annots: names(doc, usage.params, "Annots"),
    signature: names(doc, usage.params, "Signature"),
  };
}

/** /M where it names a day, else the CMS signing time, else a timestamp's genTime. */
function whenOf(m: string | null, cms: ReturnType<typeof checkDigest>["cms"]): string | null {
  return (m === null ? null : pdfDate(m)) ?? cms?.signingTime ?? cms?.timestamp?.genTime ?? null;
}

function signatureOf(doc: ObjectDoc, s: SigSource): SignatureModel {
  const t = transforms(doc, s.sig);
  const range = asRange(numbers(doc, at(doc, s.sig, "ByteRange")));
  const subFilter = nameAt(doc, s.sig, "SubFilter") ?? "";
  const checked = checkDigest(doc.bytes, range, subFilter, bytesOf(at(doc, s.sig, "Contents")));
  const kind: SignatureKind =
    s.field === null ? "usage_rights" : kindOf(doc, s.sig, t, s.certified);
  const docmdp = t.find((x) => x.method === "DocMDP")?.params ?? null;
  return {
    key: s.key,
    kind,
    field: s.field?.fullName ?? null,
    signer: textAt(doc, s.sig, "Name") ?? checked.cms?.signer ?? null,
    when: whenOf(textAt(doc, s.sig, "M"), checked.cms),
    reason: textAt(doc, s.sig, "Reason"),
    subFilter,
    byteRange: range,
    covers: coverage(doc, range),
    digest: checked.verdict,
    // A DocMDP transform without /P means 2.
    docMdp: kind === "certification" ? (pOf(numAt(doc, docmdp, "P")) ?? 2) : null,
    lock: lockFor(doc, s, t),
    usage: usageFor(doc, t),
  };
}

/** The key of a signature dictionary: its object number, or its field's when the dictionary is direct. */
const keyOf = (sigRef: ObjRef | null, field: ObjRef): SigKey =>
  String(refParts(sigRef ?? field).num) as SigKey;

/** Every signed signature field's signature, in field order, then usage rights. */
export function readSignatures(doc: ObjectDoc, fields: readonly TerminalField[]): SignatureModel[] {
  return sources(doc, fields).map((s) => signatureOf(doc, s));
}

/** Why each signature's digest got its verdict: the algorithm that judged it, or why it was not checked. */
export function digestDetails(
  doc: ObjectDoc,
  fields: readonly TerminalField[],
): Map<SigKey, string> {
  return new Map(
    sources(doc, fields).map((s) => {
      const range = asRange(numbers(doc, at(doc, s.sig, "ByteRange")));
      const sub = nameAt(doc, s.sig, "SubFilter") ?? "";
      return [
        s.key,
        checkDigest(doc.bytes, range, sub, bytesOf(at(doc, s.sig, "Contents"))).detail,
      ];
    }),
  );
}

function sources(doc: ObjectDoc, fields: readonly TerminalField[]): SigSource[] {
  const perms = dictAt(doc, catalogOf(doc), "Perms");
  const permsValue = perms === null ? null : ({ t: "dict", v: perms } as const);
  const certification = refOf(perms?.get("DocMDP"));
  const out: SigSource[] = [];
  for (const field of fields) {
    if (field.type !== "Sig") continue;
    const v = dictOf(resolve(doc, { t: "ref", v: field.ref }))?.get("V");
    const sig = resolve(doc, v);
    if (dictOf(sig) === null || sig === null) continue;
    const sigRef = refOf(v);
    out.push({
      key: keyOf(sigRef, field.ref),
      sig,
      field,
      certified: sigRef !== null && sigRef === certification,
    });
  }
  const ur = at(doc, permsValue, "UR3") ?? at(doc, permsValue, "UR");
  if (dictOf(ur) !== null && ur !== null)
    out.push({ key: "ur3" as SigKey, sig: ur, field: null, certified: false });
  return out;
}
