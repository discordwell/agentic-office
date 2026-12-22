// A page's /Annots with what an update adds to them and takes out: the array the page names, or the page's own.
import type { ObjRef } from "@agentic-office/types";
import {
  arrayOf,
  dictOf,
  pdfArray,
  refOf,
  withKey,
  type ObjectChange,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { at } from "../read/index.ts";

/** The page's /Annots after an update: its own less the removed, then the new. */
export function annotsChange(
  doc: ObjectDoc,
  page: { readonly ref: ObjRef },
  removed: ReadonlySet<ObjRef>,
  added: readonly PdfValue[],
): ObjectChange | null {
  const pageValue: PdfValue = { t: "ref", v: page.ref };
  const raw = dictOf(doc.get(page.ref))?.get("Annots");
  const own = (arrayOf(at(doc, pageValue, "Annots")) ?? []).filter((a) => {
    const r = refOf(a);
    return r === null || !removed.has(r);
  });
  const before = arrayOf(at(doc, pageValue, "Annots"))?.length ?? 0;
  if (added.length === 0 && own.length === before) return null;
  const why = added.length > 0 ? "note" : "remove_note";
  const list = pdfArray([...own, ...added]);
  const held = refOf(raw);
  if (held !== null) return { ref: held, value: list, why };
  const value = doc.get(page.ref);
  return value === null ? null : { ref: page.ref, value: withKey(value, "Annots", list), why };
}
