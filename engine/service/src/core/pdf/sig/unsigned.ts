// A signed file with its signatures taken out, for a change that none of them would outlive: each signature's field is
// empty again and draws nothing, and the file says no more that it is signed. It is written whole, so that no part of it
// stands for what was signed.
import type { ObjRef } from "@agentic-office/types";
import { dictOf, openObjects, pdfDict, refOf, type ObjectChange, type ObjectDoc, type PdfDict, type PdfValue } from "../objects/index.ts";
import { catalogOf, resolve, terminalFields, type PdfModel } from "../read/index.ts";
import { wholeOf } from "../notes/index.ts";

const without = (d: PdfDict, ...keys: readonly string[]): PdfValue => pdfDict([...d].filter(([k]) => !keys.includes(k)));

/** Null where the file does not read back the same written whole. */
export async function unsigned(doc: ObjectDoc, model: PdfModel): Promise<Uint8Array | null> {
  const root = refOf(dictOf(doc.trailer)?.get("Root"));
  const catalog = dictOf(catalogOf(doc));
  if (root === null || catalog === null) return null;
  const now = new Map<ObjRef, PdfValue>();
  const change = (ref: ObjRef, ...keys: readonly string[]): void => {
    const d = dictOf(now.get(ref) ?? doc.get(ref));
    if (d !== null) now.set(ref, without(d, ...keys));
  };
  for (const f of terminalFields(doc).filter((x) => x.type === "Sig")) {
    change(f.ref, "V");
    for (const w of f.widgets) change(w, "AP");
  }
  const form = catalog.get("AcroForm");
  const inside = dictOf(resolve(doc, form));
  const formRef = refOf(form);
  if (formRef !== null) change(formRef, "SigFlags");
  const rest = without(catalog, "Perms", "DSS", ...(formRef === null ? ["AcroForm"] : []));
  now.set(root, formRef !== null || inside === null ? rest : pdfDict([...(dictOf(rest) ?? []), ["AcroForm", without(inside, "SigFlags")]]));
  const changes = [...now].map(([ref, value]): ObjectChange => ({ ref, value, why: "fill" }));
  const opened = await openObjects(doc.append(changes).bytes);
  return opened.ok ? wholeOf(opened.doc, model.formOwn) : null;
}
