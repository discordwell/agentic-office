// What a file says of words that are blacked out besides the pages that print them: its properties, its bookmarks, what
// it has read aloud, its form's second layer, files that are attached to it, pictures of its pages and what programs
// keep in it for themselves. All of it that tells the words goes; what may hold a copy that nobody can look into goes too.
import type { ObjRef } from "@agentic-office/types";
import { textBytes } from "../fill/text-bytes.ts";
import { arrayOf, dictOf, nameOf, pdfArray, pdfDict, pdfStr, refOf, type ObjectDoc, type PdfDict, type PdfValue } from "../objects/index.ts";
import { reachable } from "../notes/history.ts";
import { catalogOf, resolve } from "../read/index.ts";
import { textAt, textString } from "../read/values.ts";
import type { Telling } from "./telling.ts";

/** What went besides the words on the pages. */
export type Copy = "properties" | "bookmarks" | "layers" | "read_aloud" | "form_layer" | "attached" | "programs";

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
const KEPT = ["PieceInfo", "Thumb", "AF", "SpiderInfo"];
const SPOKEN = ["ActualText", "Alt", "E", "T", "Title"];

const decoded = (doc: ObjectDoc, v: PdfValue | null | undefined): string => {
  const ref = refOf(v);
  const data = ref !== null && doc.get(ref)?.t === "stream" ? doc.decoded(ref) : null;
  return data instanceof Uint8Array ? new TextDecoder("utf-8").decode(data) : "";
};
/** The words of a piece of XML, without its marks. */
const saidIn = (xml: string): string => xml.replace(/<[^>]*>/gu, " ").replace(/&(?:amp|lt|gt|quot|apos);/gu, " ");

/** Takes them out; which kinds of copy there were. */
export function copiesOut(e: Edited, tells: Telling): Set<Copy> {
  const { doc } = e;
  const out = new Set<Copy>();
  const root = refOf(dictOf(doc.trailer)?.get("Root"));
  const catalog = dictOf(catalogOf(doc));
  const info = refOf(dictOf(doc.trailer)?.get("Info"));
  for (const [k, v] of info === null ? [] : (dictOf(doc.get(info)) ?? []))
    if (v.t === "str" ? tells.by(textString(v.v)) : tells.by(textAt(doc, doc.get(info as ObjRef), k) ?? "")) {
      e.entries(info as ObjRef, { [k]: null });
      out.add("properties");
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
    const kept = KEPT.filter((k) => d.has(k));
    if (kept.length > 0) {
      e.entries(ref, Object.fromEntries(kept.map((k) => [k, null])));
      out.add(kept.includes("AF") ? "attached" : "programs");
    }
    if (d.has("Metadata") && tells.by(saidIn(decoded(doc, d.get("Metadata"))))) {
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
    if (nameOf(d.get("Type")) === "OCG" && tells.by(textAt(doc, doc.get(ref), "Name") ?? "")) {
      e.entries(ref, { Name: pdfStr(textBytes("\u2026")) });
      out.add("layers");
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
}

/** Where a file still says any of the words, as strings and names of its objects say them, and texts that are not pages'. */
export function stillSaid(doc: ObjectDoc, tells: Telling, pages: ReadonlySet<ObjRef>): Said[] {
  const found: Said[] = [];
  // A name of one word is one of the format's own, or stands for nothing that anybody is shown.
  const named = (name: string): boolean => /[\p{L}\p{N}][^\p{L}\p{N}]+[\p{L}\p{N}]/u.test(name) && tells.by(name);
  const look = (v: PdfValue, key: string, on: Said["on"]): void => {
    if (v.t === "str") {
      const least = key === "JS" ? 3 : 2;
      // The names of a typeface's letters are no text.
      if (key !== "CharSet" && [textString(v.v), new TextDecoder("utf-8").decode(v.v)].some((t) => tells.by(t, least))) found.push({ key, on });
    }
    else if (v.t === "name" && named(v.v)) found.push({ key, on });
    else if (v.t === "array") for (const x of v.v) look(x, key, on);
    else {
      const d = dictOf(v);
      if (d === null) return;
      const here = d.has("FT") || (d.has("T") && d.has("Kids")) ? "field" : d.has("Subtype") && d.has("Rect") ? "mark" : on;
      for (const [k, x] of d) {
        if (key === "Dests" ? tells.by(k) : named(k)) found.push({ key: k, on: here });
        // What a signature is made of is no text.
        if (!(k === "Contents" && d.has("ByteRange"))) look(x, k, here);
      }
    }
  };
  for (const ref of reachable(doc)) {
    const v = doc.get(ref);
    if (v === null) continue;
    look(v, "", "other");
    // Texts that a file holds packed: its properties, its scripts. What a page draws is read as a page is.
    if (v.t !== "stream" || pages.has(ref)) continue;
    const has = (k: string): boolean => v.v.dict.has(k);
    const subtype = nameOf(v.v.dict.get("Subtype"));
    if (subtype === "Image" || subtype === "Form" || has("Length1") || has("FunctionType") || has("N")) continue;
    const text = decoded(doc, { t: "ref", v: ref });
    const strange = [...text.slice(0, 4000)].filter((c) => /[\u0000-\u0008\u000e-\u001f\ufffd]/u.test(c)).length;
    if (strange < 20 && !text.includes("begincmap") && tells.by(saidIn(text), nameOf(v.v.dict.get("Type")) === "Metadata" ? 2 : 3)) found.push({ key: nameOf(v.v.dict.get("Type")) ?? "stream", on: has("PatternType") ? "drawn" : "other" });
  }
  return found;
}

export const listLess = (doc: ObjectDoc, list: PdfValue | null | undefined, gone: ReadonlySet<ObjRef>): PdfValue =>
  pdfArray((arrayOf(resolve(doc, list)) ?? []).filter((x) => !gone.has(refOf(x) ?? ("" as ObjRef))));
