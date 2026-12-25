// The document's header and metadata: the version, the title, author, subject, keywords and producer from /Info or
// XMP, and the PDF/A and PDF/UA claims the XMP makes. XMP is read for these few properties only, as text.
import type { ObjectDoc, PdfValue } from "../objects/index.ts";
import type { PdfMeta } from "./model.ts";
import { decodeAttribute, decodeText } from "../../xml/index.ts";
import { at, catalogOf, nameAt, textAt } from "./values.ts";

/** "%PDF-1.7", or the catalog's /Version when it is later than the header's. */
export function headerOf(doc: ObjectDoc): string {
  const head = new TextDecoder("latin1").decode(doc.bytes.subarray(0, 1024));
  const found = /%PDF-(\d+\.\d+)/u.exec(head)?.[1] ?? "1.0";
  const catalogVersion = nameAt(doc, catalogOf(doc), "Version");
  const later = catalogVersion !== null && Number(catalogVersion) > Number(found);
  return `%PDF-${later ? catalogVersion : found}`;
}

/** One XMP property's values, as an attribute or as an element, each rdf:li when it is a list. */
function xmpValues(xmp: string, name: string): string[] {
  const attr = new RegExp(`${name}\\s*=\\s*"([^"]*)"`, "u").exec(xmp);
  if (attr?.[1] !== undefined) return [decodeAttribute(attr[1])];
  const element = new RegExp(`<${name}(?:\\s[^>]*)?>([\\s\\S]*?)</${name}>`, "u").exec(xmp)?.[1];
  if (element === undefined) return [];
  const items = [...element.matchAll(/<rdf:li(?:\s[^>]*)?>([\s\S]*?)<\/rdf:li>/gu)].map((m) => m[1] ?? "");
  return (items.length === 0 ? [element] : items)
    .map((v) => decodeText(v.replace(/<[^>]+>/gu, "")).trim())
    .filter((v) => v !== "");
}

/** One XMP property: its first value, as a title's first language is. */
const xmpProperty = (xmp: string, name: string): string | null => xmpValues(xmp, name)[0] ?? null;

/** Where a file says things of itself: its list of properties, and its XMP with the text of it, "" where it has none. */
function sourcesOf(doc: ObjectDoc): { readonly info: PdfValue | null; readonly metadata: PdfValue | null; readonly xmp: string } {
  const info = at(doc, doc.trailer, "Info");
  const metadata = at(doc, catalogOf(doc), "Metadata");
  const ref = (() => {
    const raw = catalogOf(doc);
    const m = raw?.t === "dict" ? raw.v.get("Metadata") : undefined;
    return m?.t === "ref" ? m.v : null;
  })();
  const decoded = ref === null ? null : doc.decoded(ref);
  const xmp = decoded instanceof Uint8Array ? new TextDecoder().decode(decoded) : "";
  return { info, metadata, xmp };
}
export const xmpOf = (doc: ObjectDoc): string => sourcesOf(doc).xmp;

export function readMeta(doc: ObjectDoc): PdfMeta {
  const { info, metadata, xmp } = sourcesOf(doc);
  const part = xmpProperty(xmp, "pdfaid:part");
  const conformance = xmpProperty(xmp, "pdfaid:conformance");
  return {
    title: textAt(doc, info, "Title") ?? xmpProperty(xmp, "dc:title"),
    author: textAt(doc, info, "Author") ?? (xmpValues(xmp, "dc:creator").join(", ") || null),
    subject: textAt(doc, info, "Subject") ?? xmpProperty(xmp, "dc:description"),
    keywords: textAt(doc, info, "Keywords") ?? xmpProperty(xmp, "pdf:Keywords"),
    producer: textAt(doc, info, "Producer") ?? xmpProperty(xmp, "pdf:Producer"),
    xmp: metadata?.t === "stream",
    pdfa: part === null ? null : `${part}${conformance ?? ""}`,
    pdfua: xmpProperty(xmp, "pdfuaid:part") !== null,
  };
}
