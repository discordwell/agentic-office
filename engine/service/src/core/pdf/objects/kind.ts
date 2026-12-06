// What kind of file the catalog says this is: a portfolio (/Collection), a dynamic XFA form (fields only in XFA:
// /NeedsRendering, or an /XFA packet beside no AcroForm field), or a document. The first two open read only;
// core/pdf/read puts the kind in PdfModel.
import type { ObjectDoc } from "./layer.ts";
import { arrayOf, keyOf, type PdfValue } from "./value.ts";

export type PdfFileKind = "document" | "portfolio" | "xfa_dynamic";

const resolved = (doc: ObjectDoc, value: PdfValue | null): PdfValue | null =>
  value?.t === "ref" ? doc.get(value.v) : value;

export function fileKind(doc: ObjectDoc): PdfFileKind {
  const catalog = resolved(doc, keyOf(doc.trailer, "Root"));
  if (keyOf(catalog, "Collection") !== null) return "portfolio";
  const form = resolved(doc, keyOf(catalog, "AcroForm"));
  if (keyOf(form, "XFA") === null) return "document";
  const fields = arrayOf(resolved(doc, keyOf(form, "Fields"))) ?? [];
  const needsRendering = keyOf(catalog, "NeedsRendering");
  const dynamic = (needsRendering?.t === "bool" && needsRendering.v) || fields.length === 0;
  return dynamic ? "xfa_dynamic" : "document";
}
