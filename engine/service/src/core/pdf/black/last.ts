// The last look at a file that goes out, whatever was done to it before: whether some words stand in it still, in a
// string or a name of any object, or in any stream unpacked, as somebody finds them who searches the bytes. It knows
// nothing of how they were taken out, so that no fault of that can hide itself.
import { unzlibSync } from "fflate";
import type { ObjRef } from "@agentic-office/types";
import { bytesOf, dictOf, nameOf, refOf, sameValue, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { resolve } from "../read/index.ts";
import { textString } from "../read/values.ts";
import { givenNames, MADE_UP, namesIn, saidIn } from "./copies.ts";
import { AHEAD, BEHIND, isRunOn, Telling, wordsOf } from "./telling.ts";

/** Dictionaries whose keys the file's own maker named: the states of a button, the resources of a page. */
const FREE_KEYS: ReadonlySet<string> = new Set(["N", "D", "R", "XObject", "Font", "ExtGState", "ColorSpace", "Pattern", "Shading", "Properties", "Colorants", "Dests"]);
/** Entries whose name is one of these. */
const FREE_NAMES: ReadonlySet<string> = new Set(["AS", "V", "DV"]);
/** Names that the format has for itself in what draws a page. */
const TAGS: ReadonlySet<string> = new Set("Document Part Art Sect Div BlockQuote Caption TOC TOCI Index NonStruct Private Lbl LBody Table THead TBody TFoot Span Quote Note Reference BibEntry Code Link Annot Ruby Warichu Figure Formula Form Artifact Pagination Layout Page Background Header Footer Watermark Attached Subtype Type Top Bottom Left Right BBox MCID Lang Alt ActualText Contents Pattern DeviceGray DeviceRGB DeviceCMYK Perceptual RelativeColorimetric AbsoluteColorimetric Saturation Identity Name Title".split(" "));
/** Fewer letters are found in bytes that say something else. */
const LEAST = 4;

const latin1 = (data: Uint8Array): string => new TextDecoder("latin1").decode(data);

/** The words as a text has them, and as bytes do that are no text: a letter a byte, or as UTF-8, or two of them for a letter. */
class InBytes {
  private readonly text: RegExp | null;
  private readonly bytes: RegExp | null;
  constructor(all: readonly string[]) {
    const ways = all.map((w) => w.match(/[\p{L}\p{M}]+|\p{N}+/gu) ?? []).filter((w) => w.join("").length >= LEAST || isRunOn(w[0]));
    const [before, after] = ["(?<![\\p{L}\\p{N}])", "(?![\\p{L}\\p{N}])"];
    this.text = ways.length === 0 ? null : new RegExp(ways.map((w) => `${isRunOn(w[0]) ? `(?<![${AHEAD}])` : before}${w.join("[^\\p{L}\\p{N}]*")}${isRunOn(w.at(-1)) ? `(?![${BEHIND}])` : after}`).join("|"), "iu");
    const encoded = ways.flatMap((w) => [w, w.map((x) => latin1(new TextEncoder().encode(x)))]);
    this.bytes = ways.length === 0 ? null : new RegExp(`(?<![A-Za-z0-9])(?:${encoded.map((w) => w.map((x) => x.replace(/[\\^$.*+?()[\]{}|/]/gu, "\\$&")).join("[^A-Za-z0-9]{0,3}")).join("|")})(?![A-Za-z0-9])`, "iu");
  }

  inText = (text: string): boolean => this.text?.test(text) === true;
  inBytes(data: Uint8Array): boolean {
    const text = latin1(data);
    // Letters in two bytes, the one that is nothing after the other or before it.
    const ways = text.includes("\0") ? [text, text.replace(/([^\0])\0/gu, "$1"), text.replace(/\0([^\0])/gu, "$1")] : [text];
    return ways.some((t) => this.bytes?.test(t) === true);
  }
}

const unpacked = (data: Uint8Array): Uint8Array => {
  try {
    return unzlibSync(data);
  } catch {
    return data;
  }
};

const hexIn = (text: string): string[] => [...text.matchAll(/<([\da-f\s]{8,})>/giu)].map((m) => textString(Uint8Array.from((m[1] ?? "").replace(/\s/gu, "").match(/../gu) ?? [], (h) => Number.parseInt(h, 16))));

/** Whether a stream has the words, by what it is. A typeface, a colour profile and a table of a typeface's letters have names and letters of their own. */
function inStream(doc: ObjectDoc, ref: ObjRef, v: Extract<PdfValue, { t: "stream" }>, said: Telling, bytes: InBytes): boolean {
  const { dict, raw } = v.v;
  const kind = nameOf(dict.get("Subtype")) ?? nameOf(dict.get("Type"));
  if (["Length1", "Length2", "Length3", "FunctionType"].some((k) => dict.has(k)) || ["Type1C", "CIDFontType0C", "OpenType"].includes(kind ?? "")) return false;
  // Of a picture the points are no text, but a photograph has remarks of its own beside them.
  const filter = resolve(doc, dict.get("Filter"));
  const filters = (filter?.t === "array" ? filter.v : [filter]).map((f) => nameOf(f) ?? "");
  if (kind === "Image") return /^(?:DCT|JPX)/u.test(filters.at(-1) ?? "") && bytes.inBytes(filters[0] === "FlateDecode" ? unpacked(raw) : raw);
  const decoded = doc.decoded(ref);
  if (!(decoded instanceof Uint8Array)) return bytes.inBytes(raw);
  const head = latin1(decoded.subarray(0, 4000));
  if (head.includes("begincmap") || head.slice(36, 40) === "acsp") return false;
  if (/^(?:\xef\xbb\xbf|\xfe\xff|\xff\xfe)?[\s\0]*</u.test(head)) {
    const xml = new TextDecoder(/^(?:\xfe\xff|\0<)/u.test(head) ? "utf-16be" : /^(?:\xff\xfe|<\0)/u.test(head) ? "utf-16le" : "utf-8").decode(decoded);
    return bytes.inText(saidIn(xml)) || (kind === "XML" && namesIn(xml).some(bytes.inText));
  }
  // What draws a page has no name of its own: only strings, tags and remarks say something in it.
  if (kind === "Form" || dict.has("PatternType") || (kind === null && /(?:^|\s)(?:BT|Do|re|cm|BMC|BDC)\s/u.test(head))) {
    const text = latin1(decoded);
    const tags = new Set([...text.matchAll(/\/([^\s/<>[\]()%]+)/gu)].map((m) => (m[1] ?? "").replace(/#([\da-f]{2})/giu, (_, h: string) => String.fromCharCode(Number.parseInt(h, 16)))));
    return [...text.matchAll(/\((?:[^\\()]|\\[\s\S])*\)|%[^\r\n]*/gu)].some((m) => bytes.inText(m[0])) || hexIn(text).some(bytes.inText) || [...tags].some((t) => !TAGS.has(t) && said.named(t));
  }
  return bytes.inBytes(decoded) || bytes.inText(new TextDecoder("utf-8").decode(decoded)) || (decoded.length < 4_000_000 && hexIn(latin1(decoded)).some(bytes.inText));
}

/** What of one object, or of the file's trailer, says the words, by the key it stands under. */
function placesIn(doc: ObjectDoc, ref: ObjRef | null, said: Telling, bytes: InBytes): string[] {
  const out: string[] = [];
  const look = (v: PdfValue, key: string, of: string | null): void => {
    const s = v.t === "str" ? bytesOf(v) : null;
    const says = (t: string): boolean => (MADE_UP.has(key) && !(key === "T" && of === "mark") ? said.named(t) : said.all(t));
    // The names of a typeface's letters are no text, nor is what a signature is made of.
    if (s !== null && key !== "CharSet" && (says(textString(s)) || says(new TextDecoder("utf-8").decode(s)))) out.push(key);
    else if (v.t === "name" && (FREE_NAMES.has(key) || (key === "Name" && of === "drawing")) && said.named(v.v)) out.push(key);
    else if (v.t === "array") {
      const [kind, colour] = v.v;
      if (["Separation", "DeviceN"].includes(nameOf(kind) ?? "") && colour !== undefined && (colour.t === "array" ? colour.v : [colour]).some((c) => said.named(nameOf(c) ?? ""))) out.push("Separation");
      for (const x of v.v) look(x, key, of);
    } else {
      const d = dictOf(v);
      const here = d?.has("Rect") === true && nameOf(d.get("Subtype")) !== "Widget" ? "mark" : ["Image", "Form"].includes(nameOf(d?.get("Subtype")) ?? "") ? "drawing" : null;
      for (const [k, x] of d ?? []) {
        if (FREE_KEYS.has(key) && said.named(k)) out.push(key);
        if (!(k === "Contents" && d?.has("ByteRange") === true)) look(x, k, here);
      }
    }
  };
  const v = ref === null ? doc.trailer : doc.get(ref);
  if (v === null || ["XRef", "ObjStm"].includes(nameOf(dictOf(v)?.get("Type")) ?? "")) return out;
  look(v, "", null);
  if (ref !== null && ref === refOf(dictOf(doc.trailer)?.get("Info")) && givenNames(dictOf(v) ?? new Map()).some(([, name]) => said.all(name))) out.push("Info");
  if (ref !== null && v.t === "stream" && inStream(doc, ref, v, said, bytes)) out.push("stream");
  return out;
}

/** Where a file has any of the words, by the keys they stand under. `was`: a state it was made from, whose own places of them count for nothing. */
export function wordsLeft(doc: ObjectDoc, words: readonly string[], was: ObjectDoc | null = null): string[] {
  const [said, bytes] = [new Telling(words.filter((w) => wordsOf(w).length > 0)), new InBytes(words)];
  if (!said.any) return [];
  const had = was === null || doc.revisions.length <= was.revisions.length ? 0 : was.revisions.length;
  const trailer = was === null ? placesIn(doc, null, said, bytes) : [];
  return [...trailer, ...doc.refs().flatMap((ref) => {
    if (doc.revisionOf(ref) < had) return [];
    const [now, before] = [doc.get(ref), was?.get(ref) ?? null];
    if (now !== null && before !== null && sameValue(now, before)) return [];
    const places = placesIn(doc, ref, said, bytes);
    return places.length > 0 && was !== null && before !== null ? places.slice(placesIn(was, ref, said, bytes).length) : places;
  })];
}
