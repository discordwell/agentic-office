// The document's header and metadata: the version, the title, author, subject, keywords and producer from /Info or
// XMP, and the PDF/A and PDF/UA claims the XMP makes. XMP is read for these few properties only, as text.
import type { ObjectDoc } from "../objects/index.ts";
import type { PdfMeta } from "./model.ts";
import { at, catalogOf, nameAt, textAt } from "./values.ts";

/** "%PDF-1.7", or the catalog's /Version when it is later than the header's. */
export function headerOf(doc: ObjectDoc): string {
  const head = new TextDecoder("latin1").decode(doc.bytes.subarray(0, 1024));
  const found = /%PDF-(\d+\.\d+)/u.exec(head)?.[1] ?? "1.0";
  const catalogVersion = nameAt(doc, catalogOf(doc), "Version");
  const later = catalogVersion !== null && Number(catalogVersion) > Number(found);
  return `%PDF-${later ? catalogVersion : found}`;
}

/** One XMP property, as an attribute or as an element, its first rdf:li when it is a list. */
export function xmpProperty(xmp: string, name: string): string | null {
  const attr = new RegExp(`${name}\\s*=\\s*"([^"]*)"`, "u").exec(xmp);
  if (attr?.[1] !== undefined) return attr[1];
  const element = new RegExp(`<${name}(?:\\s[^>]*)?>([\\s\\S]*?)</${name}>`, "u").exec(xmp)?.[1];
  if (element === undefined) return null;
  const li = /<rdf:li(?:\s[^>]*)?>([\s\S]*?)<\/rdf:li>/u.exec(element)?.[1];
  return (li ?? element).replace(/<[^>]+>/gu, "").trim() || null;
}

export function readMeta(doc: ObjectDoc): PdfMeta {
  const info = at(doc, doc.trailer, "Info");
  const metadata = at(doc, catalogOf(doc), "Metadata");
  const ref = (() => {
    const raw = catalogOf(doc);
    const m = raw?.t === "dict" ? raw.v.get("Metadata") : undefined;
    return m?.t === "ref" ? m.v : null;
  })();
  const decoded = ref === null ? null : doc.decoded(ref);
  const xmp = decoded instanceof Uint8Array ? new TextDecoder().decode(decoded) : "";
  const part = xmpProperty(xmp, "pdfaid:part");
  const conformance = xmpProperty(xmp, "pdfaid:conformance");
  return {
    title: textAt(doc, info, "Title") ?? xmpProperty(xmp, "dc:title"),
    author: textAt(doc, info, "Author") ?? xmpProperty(xmp, "dc:creator"),
    subject: textAt(doc, info, "Subject") ?? xmpProperty(xmp, "dc:description"),
    keywords: textAt(doc, info, "Keywords") ?? xmpProperty(xmp, "pdf:Keywords"),
    producer: textAt(doc, info, "Producer") ?? xmpProperty(xmp, "pdf:Producer"),
    xmp: metadata?.t === "stream",
    pdfa: part === null ? null : `${part}${conformance ?? ""}`,
    pdfua: xmpProperty(xmp, "pdfuaid:part") !== null,
  };
}
