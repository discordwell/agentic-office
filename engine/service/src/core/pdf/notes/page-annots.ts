// A page's /Annots with what an update adds to them and takes out: the array the page names, or the page's own.
import type { ObjRef } from "@agentic-office/types";
import {
  arrayOf,
  dictOf,
  nameOf,
  pdfArray,
  refOf,
  withKey,
  type ObjectChange,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { at, resolve } from "../read/index.ts";

/** What an update adds to a page's list: at its end, over all the rest, or under the first of `under` that the page has. */
export interface Listed {
  readonly value: PdfValue;
  readonly under?: ReadonlySet<ObjRef>;
}

/** The page's /Annots after an update: its own less the removed, with the new ones among them. `shared`: arrays that other pages have too. */
export function annotsChange(
  doc: ObjectDoc,
  page: { readonly ref: ObjRef },
  removed: ReadonlySet<ObjRef>,
  added: readonly Listed[],
  shared: ReadonlySet<ObjRef> = new Set(),
): ObjectChange | null {
  const pageValue: PdfValue = { t: "ref", v: page.ref };
  const raw = dictOf(doc.get(page.ref))?.get("Annots");
  const before = arrayOf(at(doc, pageValue, "Annots")) ?? [];
  const all = before.filter((a) => !removed.has(refOf(a) ?? ("" as ObjRef)));
  if (added.length === 0 && all.length === before.length) return null;
  for (const { value, under } of added) {
    const k = under === undefined ? -1 : all.findIndex((a) => under.has(refOf(a) ?? ("" as ObjRef)));
    all.splice(k < 0 ? all.length : k, 0, value);
  }
  const why = added.length > 0 ? "note" : "remove_note";
  const list = pdfArray(all);
  const held = refOf(raw);
  if (held !== null && !shared.has(held)) return { ref: held, value: list, why };
  const value = doc.get(page.ref);
  return value === null ? null : { ref: page.ref, value: withKey(value, "Annots", list), why };
}

/** The arrays that are the /Annots of more than one page. */
export function sharedAnnots(doc: ObjectDoc, pages: readonly { readonly ref: ObjRef }[]): Set<ObjRef> {
  const refs = pages.flatMap((p) => refOf(dictOf(doc.get(p.ref))?.get("Annots")) ?? []);
  return new Set(refs.filter((r, i) => refs.indexOf(r) !== i));
}

/** The popups of a mark on a page: the one it names, and those that name it. */
export function popupsOf(doc: ObjectDoc, page: { readonly ref: ObjRef } | undefined, mark: ObjRef): ObjRef[] {
  const named = refOf(dictOf(doc.get(mark))?.get("Popup"));
  const naming = (page === undefined ? [] : (arrayOf(at(doc, { t: "ref", v: page.ref }, "Annots")) ?? [])).flatMap((a) => {
    const d = dictOf(resolve(doc, a));
    return nameOf(d?.get("Subtype")) === "Popup" && refOf(d?.get("Parent")) === mark ? (refOf(a) ?? []) : [];
  });
  return [...new Set([...(named === null ? [] : [named]), ...naming])];
}
