// What a file says of words that are blacked out besides the pages that print them: its properties, its bookmarks, what
// it has read aloud, its form's second layer, files that are attached to it, pictures of its pages and what programs
// keep in it for themselves. All of it that tells the words goes; what may hold a copy that nobody can look into goes too.
import type { ObjRef } from "@agentic-office/types";
import { textBytes } from "../fill/text-bytes.ts";
import { arrayOf, dictOf, nameOf, pdfArray, pdfDict, pdfStr, refOf, type ObjectDoc, type PdfDict, type PdfValue } from "../objects/index.ts";
import { reachable } from "../notes/history.ts";
import { catalogOf, resolve } from "../read/index.ts";
import { textAt, textString } from "../read/values.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { drawnIn } from "./said.ts";
import type { Telling } from "./telling.ts";

/** What went besides the words on the pages. */
export type Copy = "page_labels" | "properties" | "bookmarks" | "layers" | "read_aloud" | "form_layer" | "attached" | "programs";

/** The objects of a file as they are to be written, by number. */
export class Edited {
  readonly now: Map<ObjRef, PdfValue> = new Map();
  readonly doc: ObjectDoc;
  constructor(doc: ObjectDoc) {
    this.doc = doc;
  }
  dict(ref: ObjRef): PdfDict | null {
    return dictOf(this.now.get(ref) ?? this.doc.get(ref));
  }
  set(ref: ObjRef, value: PdfValue): void {
    this.now.set(ref, value);
  }
  /** The object's dictionary with some of its entries other ones; null takes one out. */
  entries(ref: ObjRef, more: Readonly<Record<string, PdfValue | null>>): void {
    const value = this.now.get(ref) ?? this.doc.get(ref);
    const d = dictOf(value);
    if (value === null || value === undefined || d === null) return;
    const next = new Map(d);
    for (const [k, v] of Object.entries(more)) {
      if (v === null) next.delete(k);
      else next.set(k, v);
    }
    this.set(ref, value.t === "stream" ? { t: "stream", v: { dict: next, raw: value.v.raw } } : pdfDict([...next]));
  }
}

/** Entries that hold what a program keeps for itself, a small picture of a page, or a file that goes with an object. */
const KEPT = ["PieceInfo", "Thumb", "AF", "SpiderInfo", "EF"];
/** A value without them, also in the values that it holds itself; the same one where it has none. */
function bare(v: PdfValue, had: Set<string>): PdfValue {
  if (v.t === "array") {
    const now = v.v.map((x) => bare(x, had));
    return now.some((x, k) => x !== v.v[k]) ? pdfArray(now) : v;
  }
  const d = dictOf(v);
  if (d === null) return v;
  const now = [...d].flatMap(([k, x]): [string, PdfValue][] => {
    if (KEPT.includes(k)) had.add(k);
    return KEPT.includes(k) ? [] : [[k, bare(x, had)]];
  });
  if (now.length === d.size && now.every(([k, x]) => x === d.get(k))) return v;
  return v.t === "stream" ? { t: "stream", v: { dict: new Map(now), raw: v.v.raw } } : pdfDict(now);
}
const SPOKEN = ["ActualText", "Alt", "E", "T", "Title"];

const decoded = (doc: ObjectDoc, v: PdfValue | null | undefined): string => {
  const ref = refOf(v);
  const data = ref !== null && doc.get(ref)?.t === "stream" ? doc.decoded(ref) : null;
  if (!(data instanceof Uint8Array)) return "";
  // A text in two bytes for each letter has a zero in every other place.
  const zeros = [0, 1].map((k) => data.subarray(0, 200).filter((b, i) => i % 2 === k && b === 0).length);
  const wide = Math.min(200, data.length) / 4;
  return new TextDecoder((zeros[0] ?? 0) > wide ? "utf-16be" : (zeros[1] ?? 0) > wide ? "utf-16le" : "utf-8").decode(data);
};
/** The words of a piece of XML, those of its attributes among them, without its marks; any other text as it is. */
export const saidIn = (xml: string): string =>
  !/[<&]/u.test(xml)
    ? xml
    : `${xml.replace(/<[^>]*>/gu, " ")} ${xml.replace(/<[^>]*>/gu, "")} ${[...xml.matchAll(/<[^>?!][^>]*>/gu)].flatMap((m) => [...m[0].matchAll(/=\s*(?:"([^"]*)"|'([^']*)')/gu)].map((v) => v[1] ?? v[2])).filter((v) => !/^https?:\/\/(?:www\.w3\.org|ns\.adobe\.com|purl\.org|www\.aiim\.org)\//u.test(v ?? "")).join(" \n ")}`
        .replace(/&#(?:x([\da-f]{1,6})|(\d{1,7}));/giu, (_, hex: string | undefined, dec: string | undefined) => {
          const n = Number.parseInt(hex ?? dec ?? "", hex === undefined ? 10 : 16);
          return n > 0 && n <= 0x10ffff ? String.fromCodePoint(n) : " ";
        })
        .replace(/&(?:amp|lt|gt|quot|apos);/gu, " ");

/** The properties that the format has names for. */
export const PROPERTIES: ReadonlySet<string> = new Set(["Title", "Author", "Subject", "Keywords", "Creator", "Producer", "CreationDate", "ModDate", "Trapped"]);
/** The names of the others as a person reads them, of a file's list of its properties: a name is bytes, most often of UTF-8. */
export const givenNames = (info: PdfDict): (readonly [key: string, name: string])[] =>
  [...info.keys()].filter((k) => !PROPERTIES.has(k)).map((k) => [k, /[^\0-\xff]/u.test(k) ? k : new TextDecoder("utf-8").decode(latin1Bytes(k))] as const);
/** What everybody calls the namespaces of metadata, and the names that these have for properties and their parts: others are somebody's own. */
const SPACES = /^(?:x|xml|xmlns|rdf|dc|pdf|pdf[aux]*id|pdfx|pdfaExtension|pdfaSchema|pdfaProperty|pdfaType|pdfaField|xmp\w*|xap\w*|st[A-Z]\w*|photoshop|tiff|exif|aux|crs)$/u;
const NAMES: ReadonlySet<string> = new Set(
  "RDF Description Alt Bag Seq li about parseType resource lang xmpmeta xmptk title creator description subject format date language rights publisher contributor identifier relation source type coverage CreateDate ModifyDate MetadataDate CreatorTool Identifier Label Nickname Rating Thumbnails BaseURL Advisory Author Creator Title Subject Producer Keywords PDFVersion Trapped DocumentID InstanceID OriginalDocumentID VersionID RenditionClass DerivedFrom History Versions Manager documentID instanceID originalDocumentID renditionClass action when changed softwareAgent parameters part conformance amd corr rev Marked WebStatement Owner UsageTerms Certificate NPages MaxPageSize Fonts Colorants PlateNames SwatchGroups HasVisibleTransparency HasVisibleOverprint schemas schema namespaceURI prefix property name valueType category field unit w h SourceModified".split(" "),
);
/** The names in a piece of metadata that somebody gave, with a sign that no name may have as it was: Acrobat writes it as \u2182 and its number, others between `_x` and `_`. */
export const namesIn = (xml: string): string[] =>
  [...xml.matchAll(/<(?:([^\s<>/="':?!]+):)?([^\s<>/="':?!]+)(?=[\s>/])|\s([^\s<>/="':?!]+):([^\s<>/="':]+)(?=\s*=)/gu)]
    .flatMap(([, space, name, spaceOf, attribute]) => [...[space ?? spaceOf ?? ""].filter((n) => !SPACES.test(n)), ...[name ?? attribute ?? ""].filter((n) => !NAMES.has(n))])
    .filter((n) => n !== "")
    .map((n) => n.replace(/\u2182([\da-f]{4})|_x([\da-f]{4})_/giu, (_, a: string | undefined, b: string | undefined) => String.fromCharCode(Number.parseInt(a ?? b ?? "", 16))));

/** Takes them out; which kinds of copy there were. */
export function copiesOut(e: Edited, tells: Telling): Set<Copy> {
  const { doc } = e;
  const out = new Set<Copy>();
  const root = refOf(dictOf(doc.trailer)?.get("Root"));
  const catalog = dictOf(catalogOf(doc));
  const info = refOf(dictOf(doc.trailer)?.get("Info"));
  const properties = info === null ? null : dictOf(doc.get(info));
  if (info !== null && properties !== null) {
    const named = new Set(givenNames(properties).flatMap(([k, name]) => (tells.keyed(name) ? [k] : [])));
    const told = [...properties].filter(([k, v]) => named.has(k) || tells.by(v.t === "str" ? textString(v.v) : (textAt(doc, doc.get(info), k) ?? "")));
    e.entries(info, Object.fromEntries(told.map(([k]) => [k, null])));
    if (told.length > 0) out.add("properties");
  }
  if (root !== null && catalog !== null) {
    const names = resolve(doc, catalog.get("Names"));
    const held = dictOf(names);
    if (held?.has("EmbeddedFiles") === true) {
      e.entries(root, { Names: pdfDict([...held].filter(([k]) => k !== "EmbeddedFiles")) });
      out.add("attached");
    }
    if (catalog.has("Collection")) e.entries(root, { Collection: null });
    const form = resolve(doc, catalog.get("AcroForm"));
    if (dictOf(form)?.has("XFA") === true) {
      e.entries(root, { AcroForm: pdfDict([...(dictOf(form) ?? [])].filter(([k]) => k !== "XFA")) });
      out.add("form_layer");
    }
  }
  for (const ref of reachable(doc)) {
    const d = dictOf(doc.get(ref));
    if (d === null) continue;
    const had = new Set<string>();
    const value = e.now.get(ref) ?? doc.get(ref);
    const now = value === null ? null : bare(value, had);
    if (now !== null && had.size > 0) {
      e.set(ref, now);
      out.add(had.has("AF") || had.has("EF") ? "attached" : "programs");
    }
    const metadata = d.has("Metadata") ? decoded(doc, d.get("Metadata")) : "";
    if (tells.by(saidIn(metadata)) || namesIn(metadata).some((n) => tells.keyed(n))) {
      e.entries(ref, { Metadata: null });
      out.add("properties");
    }
    // A structure element, and a bookmark.
    const [element, bookmark] = [d.has("S") && (d.has("P") || nameOf(d.get("Type")) === "StructElem"), d.has("Title") && d.has("Parent") && !d.has("S")];
    for (const k of element ? SPOKEN : [])
      if (d.has(k) && tells.by(textAt(doc, doc.get(ref), k) ?? "")) {
        e.entries(ref, { [k]: null });
        out.add("read_aloud");
      }
    // What a field says of itself as the pointer rests on it.
    if (d.has("TU") && tells.by(textAt(doc, doc.get(ref), "TU") ?? "")) {
      e.entries(ref, { TU: null });
      out.add("read_aloud");
    }
    if (nameOf(d.get("Type")) === "OCG" && tells.by(textAt(doc, doc.get(ref), "Name") ?? "")) {
      e.entries(ref, { Name: pdfStr(textBytes("\u2026")) });
      out.add("layers");
    }
    // What a thread of articles says of itself.
    const thread = d.has("F") ? dictOf(d.get("I")) : null;
    const told = [...(thread ?? [])].filter(([, v]) => v.t === "str" && tells.by(textString(v.v))).map(([k]) => k);
    if (thread !== null && told.length > 0) {
      e.entries(ref, { I: pdfDict([...thread].filter(([k]) => !told.includes(k))) });
      out.add("properties");
    }
    // What stands before the numbers of pages, as viewers show them.
    const labels = d.get("PageLabels")?.t === "dict" ? dictOf(d.get("PageLabels")) : d;
    const nums = arrayOf(resolve(doc, labels?.get("Nums"))) ?? [];
    const plain = nums.map((v): PdfValue => (dictOf(resolve(doc, v))?.has("P") === true && tells.by(textAt(doc, v, "P") ?? "") ? pdfDict([...(dictOf(resolve(doc, v)) ?? [])].filter(([k]) => k !== "P")) : v));
    if (labels !== null && plain.some((v, k) => v !== nums[k])) {
      e.entries(ref, labels === d ? { Nums: pdfArray(plain) } : { PageLabels: pdfDict([...new Map([...labels, ["Nums", pdfArray(plain)]])]) });
      out.add("page_labels");
    }
    if (bookmark && tells.by(textAt(doc, doc.get(ref), "Title") ?? "")) {
      e.entries(ref, { Title: pdfStr(textBytes("\u2026")) });
      out.add("bookmarks");
    }
  }
  return out;
}

/** Something that still says some of the words: under a key of a field, of a mark, of what a page is drawn with, or of another object. */
export interface Said {
  readonly key: string;
  readonly on: "field" | "mark" | "drawn" | "other";
  /** The object that says it; null for the file's trailer. */
  readonly ref: ObjRef | null;
}

/** What a string may say: a text in the file's own letters or as UTF-8, or in two bytes for each. One of other bytes, as a table of colours, says nothing. */
export function textsOf(s: Uint8Array): string[] {
  if (s[0] === 0xfe && s[1] === 0xff) return [textString(s)];
  if (s[0] === 0xff && s[1] === 0xfe) return [new TextDecoder("utf-16le").decode(s)];
  if (!s.some((b) => b < 0x09 || (b > 0x0d && b < 0x18))) return [textString(s), new TextDecoder("utf-8").decode(s)];
  const isWide = (first: number): boolean => s.length > 3 && s.length % 2 === 0 && s.every((b, i) => i % 2 !== first || b === 0);
  return isWide(0) ? [new TextDecoder("utf-16be").decode(s)] : isWide(1) ? [new TextDecoder("utf-16le").decode(s)] : [];
}

const OWN_NAMES: ReadonlySet<string> = new Set(["SubFilter", "BaseFont", "FontName", "FontFamily", "RoleMap", "ClassMap", "S"]);
/** Entries whose strings a program makes for itself, of figures and names. */
export const MADE_UP: ReadonlySet<string> = new Set(["T", "NM", "ID", "M", "CreationDate", "ModDate", "DA", "DS", "Ordering", "Registry", "Names", "Dests", "D", "Dest", "Panose", "Limits", "AOBlacked"]);

/** Where a file still says any of the words, as strings and names of its objects say them, and texts that are not pages'. */
export function stillSaid(doc: ObjectDoc, tells: Telling, pages: ReadonlySet<ObjRef>): Said[] {
  const found: Said[] = [];
  let own: ObjRef | null = null;
  // A name of one word is one of the format's own, or stands for nothing that anybody is shown.
  const named = (name: string): boolean => /[\p{L}\p{N}][^\p{L}\p{N}]+[\p{L}\p{N}]/u.test(name) && tells.by(name);
  const seen = new Set<ObjRef>();
  const next: { readonly ref: ObjRef; readonly key: string; readonly on: Said["on"] }[] = [];
  const look = (v: PdfValue, key: string, on: Said["on"]): void => {
    if (v.t === "ref") {
      if (!seen.has(v.v)) next.push({ ref: v.v, key, on });
      seen.add(v.v);
    } else if (v.t === "str") {
      const least = key === "JS" ? 3 : 2;
      // The names of a typeface's letters are no text.
      if (key !== "CharSet" && textsOf(v.v).some((t) => (MADE_UP.has(key) ? tells.named(t) || (key === "T" && on === "mark" && tells.by(t)) : tells.by(t, least)))) found.push({ key, on, ref: own });
    } else if (v.t === "name") {
      if (named(v.v)) found.push({ key, on, ref: own });
    } else if (v.t === "array") for (const x of v.v) look(x, key, on);
    else {
      const d = dictOf(v);
      if (d === null) return;
      if (key === "Info" && givenNames(d).some(([, name]) => tells.keyed(name))) found.push({ key, on, ref: own });
      const here = d.has("FT") || (d.has("T") && d.has("Kids")) ? "field" : d.has("Subtype") && d.has("Rect") ? "mark" : on;
      for (const [k, x] of d) {
        if (key === "Dests" ? tells.named(k) : named(k)) found.push({ key: k, on: here, ref: own });
        // What a signature is made of is no text, and how it is packed is a name of the format's, as a typeface's is its own.
        if (!(k === "Contents" && d.has("ByteRange")) && !OWN_NAMES.has(k)) look(x, k, here);
      }
    }
  };
  for (const [k, v] of dictOf(doc.trailer) ?? []) if (["Root", "Info"].includes(k)) look(v, k, "other");
  for (let to = next.pop(); to !== undefined; to = next.pop()) {
    const { ref, key, on } = to;
    const v = doc.get(ref);
    if (v === null) continue;
    own = ref;
    // What a page shows, or a mark, is of the page's or of the mark's own.
    look(v, key, dictOf(v)?.has("MediaBox") === true || nameOf(dictOf(v)?.get("Type")) === "Page" ? "other" : on);
    // Texts that a file holds packed: its properties, its scripts. What a page draws is read as a page is.
    if (v.t !== "stream" || pages.has(ref)) continue;
    const has = (k: string): boolean => v.v.dict.has(k);
    const subtype = nameOf(v.v.dict.get("Subtype"));
    if (subtype === "Image" || subtype === "Form" || has("PatternType") || has("Length1") || has("FunctionType") || has("N")) continue;
    const text = decoded(doc, { t: "ref", v: ref });
    const strange = [...text.slice(0, 4000)].filter((c) => /[\u0000-\u0008\u000e-\u001f\ufffd]/u.test(c)).length;
    const properties = nameOf(v.v.dict.get("Type")) === "Metadata";
    if (strange < 20 && !text.includes("begincmap") && (tells.by(saidIn(text), properties ? 2 : 3) || (properties && namesIn(text).some((n) => tells.keyed(n))))) found.push({ key: properties ? "Metadata" : key, on, ref });
  }
  return found;
}

/** Drawings that are no page's own, and still say all of the words: a form, a mark's look, a tile. */
export function stillDrawn(doc: ObjectDoc, said: Telling): Said[] {
  return [...reachable(doc)].flatMap((ref) => {
    const d = doc.get(ref)?.t === "stream" ? dictOf(doc.get(ref)) : null;
    const tile = d?.has("PatternType") === true;
    if (d === null || !(tile || nameOf(d.get("Subtype")) === "Form") || !said.drawn(drawnIn(doc, { t: "ref", v: ref }, null))) return [];
    return [{ key: tile ? "Pattern" : "XObject", on: "drawn" as const, ref }];
  });
}

export const listLess = (doc: ObjectDoc, list: PdfValue | null | undefined, gone: ReadonlySet<ObjRef>): PdfValue =>
  pdfArray((arrayOf(resolve(doc, list)) ?? []).filter((x) => !gone.has(refOf(x) ?? ("" as ObjRef))));
