// The last look at a file that goes out, whatever was done to it before: whether some words stand in it still, in a
// string or a name of any object, or in any stream unpacked, as somebody finds them who searches the bytes. It knows
// nothing of how they were taken out, so that no fault of that can hide itself.
import { unzlibSync } from "fflate";
import type { ObjRef } from "@agentic-office/types";
import { bytesOf, dictOf, nameOf, refOf, sameValue, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { resolve } from "../read/index.ts";
import { textString } from "../read/values.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { givenNames, MADE_UP, namesIn, saidIn, textsOf } from "./copies.ts";
import { flat, isRunOn, Telling, wordsOf } from "./telling.ts";

/** Dictionaries whose keys the file's own maker named: the states of a button, the resources of a page. */
const FREE_KEYS: ReadonlySet<string> = new Set(["N", "D", "R", "XObject", "Font", "ExtGState", "ColorSpace", "Pattern", "Shading", "Properties", "Colorants", "Dests"]);
/** Entries whose name is one of these. */
const FREE_NAMES: ReadonlySet<string> = new Set(["AS", "V", "DV"]);
/** Names that the format has for itself in what draws a page. */
const TAGS: ReadonlySet<string> = new Set("Document Part Art Sect Div BlockQuote Caption TOC TOCI Index NonStruct Private Lbl LBody Table THead TBody TFoot Span Quote Note Reference BibEntry Code Link Annot Ruby Warichu Figure Formula Form Artifact Pagination Layout Page Background Header Footer Watermark Attached Subtype Type Top Bottom Left Right BBox MCID Lang Alt ActualText Contents Pattern DeviceGray DeviceRGB DeviceCMYK Perceptual RelativeColorimetric AbsoluteColorimetric Saturation Identity Name Title".split(" "));
/** Fewer letters are found in bytes that say something else. */
const LEAST = 4;

const latin1 = (data: Uint8Array): string => new TextDecoder("latin1").decode(data);

/** A word that no name has, between texts that do not go on in one another. */
const APART = " \u16a0 ";
/** A run of signs that a person may have written, in bytes that say other things too. */
const RUN = /[^\p{C}\ufffd]{6,}/gu;
/** The texts in bytes that are not only text, whichever way a letter is written there: as UTF-8, a byte for each, or two with one that is nothing. */
function textsIn(data: Uint8Array): string[] {
  const plain = latin1(data);
  const narrow = plain.includes("\0") ? [plain.replace(/([^\0])\0/gu, "$1")] : [];
  return [new TextDecoder("utf-8").decode(data), plain, ...narrow].flatMap((t) => (t.match(RUN) ?? []).filter((r) => (r.match(/[\p{L}\p{N} ]/gu) ?? []).length > 0.7 * r.length));
}

/** The words in what a stream holds: in its texts, however they are written there, and in bytes that are no text, as they are. */
class InStreams {
  private readonly texts: Telling;
  private readonly bytes: RegExp | null;
  constructor(all: readonly string[]) {
    const long = all.filter((w) => flat(w).length >= LEAST || isRunOn(flat(w)[0]));
    this.texts = new Telling(long);
    const ways = long.map((w) => w.match(/[\p{L}\p{M}]+|\p{N}+/gu) ?? []);
    const encoded = ways.flatMap((w) => [w, w.map((x) => latin1(new TextEncoder().encode(x)))]);
    this.bytes = ways.length === 0 ? null : new RegExp(`(?<![A-Za-z0-9])(?:${encoded.map((w) => w.map((x) => x.replace(/[\\^$.*+?()[\]{}|/]/gu, "\\$&")).join("[^A-Za-z0-9]{0,3}")).join("|")})(?![A-Za-z0-9])`, "iu");
  }

  inTexts(texts: readonly string[]): boolean {
    return this.texts.any && this.texts.those(texts.join(APART), true).length > 0;
  }
  inBytes(data: Uint8Array): boolean {
    const text = latin1(data);
    // Letters in two bytes, the one that is nothing after the other or before it.
    const ways = text.includes("\0") ? [text, text.replace(/([^\0])\0/gu, "$1"), text.replace(/\0([^\0])/gu, "$1")] : [text];
    return ways.some((t) => this.bytes?.test(t) === true);
  }
  inData(data: Uint8Array): boolean {
    return this.inBytes(data) || this.inTexts(textsIn(data));
  }
}

/** The remarks that a photograph has before its points, each a part of its own. */
function remarksIn(photo: Uint8Array): Uint8Array[] {
  const out: Uint8Array[] = [];
  for (let at = 2; photo[at] === 0xff && photo[at + 1] !== 0xda && at + 4 < photo.length;) {
    const [kind, end] = [photo[at + 1] ?? 0, at + 2 + ((photo[at + 2] ?? 0) << 8) + (photo[at + 3] ?? 0)];
    if ((kind >= 0xe0 && kind <= 0xef) || kind === 0xfe) out.push(photo.subarray(at + 4, end));
    at = Math.max(end, at + 4);
  }
  return out;
}

const unpacked = (data: Uint8Array): Uint8Array => {
  try {
    return unzlibSync(data);
  } catch {
    return data;
  }
};

/** What the strings of a page's content say, those that are text: letters of two bytes are numbers of a typeface, unless they begin as a text does. */
const stringsIn = (content: string): string[] =>
  [
    ...[...content.matchAll(/\((?:[^\\()]|\\[\s\S])*\)/gu)].map((m) => m[0].slice(1, -1)),
    ...[...content.matchAll(/<([\da-f\s]{8,})>/giu)].map((m) => (m[1] ?? "").replace(/\s/gu, "").replace(/../gu, (h) => String.fromCharCode(Number.parseInt(h, 16)))),
  ].flatMap((t) => (t.startsWith("\xfe\xff") ? [textString(latin1Bytes(t))] : t.includes("\0") ? [] : [t]));

/** Whether a stream has the words, by what it is. A typeface, a colour profile and a table of a typeface's letters have names and letters of their own. */
function inStream(doc: ObjectDoc, ref: ObjRef, v: Extract<PdfValue, { t: "stream" }>, said: Telling, bytes: InStreams): boolean {
  const { dict, raw } = v.v;
  const kind = nameOf(dict.get("Subtype")) ?? nameOf(dict.get("Type"));
  if (["Length1", "Length2", "Length3", "FunctionType"].some((k) => dict.has(k)) || ["Type1C", "CIDFontType0C", "OpenType"].includes(kind ?? "")) return false;
  // Of a picture the points are no text, but a photograph has remarks of its own beside them.
  const filter = resolve(doc, dict.get("Filter"));
  const filters = (filter?.t === "array" ? filter.v : [filter]).map((f) => nameOf(f) ?? "");
  if (kind === "Image") {
    const photo = filters[0] === "FlateDecode" ? unpacked(raw) : raw;
    return /^(?:DCT|JPX)/u.test(filters.at(-1) ?? "") && (bytes.inBytes(photo) || remarksIn(photo).some((r) => bytes.inTexts(textsIn(r))));
  }
  const decoded = doc.decoded(ref);
  if (!(decoded instanceof Uint8Array)) return bytes.inData(raw);
  const head = latin1(decoded.subarray(0, 4000));
  if (head.includes("begincmap") || head.slice(36, 40) === "acsp") return false;
  if (/^(?:\xef\xbb\xbf|\xfe\xff|\xff\xfe)?[\s\0]*</u.test(head)) {
    const xml = new TextDecoder(/^(?:\xfe\xff|\0<)/u.test(head) ? "utf-16be" : /^(?:\xff\xfe|<\0)/u.test(head) ? "utf-16le" : "utf-8").decode(decoded);
    return bytes.inTexts([saidIn(xml), ...(kind === "XML" ? namesIn(xml) : [])]);
  }
  // What draws a page has no name of its own: only strings, tags and remarks say something in it.
  if (kind === "Form" || dict.has("PatternType") || (kind === null && /(?:^|\s)(?:BT|Do|re|cm|BMC|BDC)\s/u.test(head))) {
    const text = latin1(decoded);
    const tags = new Set([...text.matchAll(/\/([^\s/<>[\]()%]+)/gu)].map((m) => (m[1] ?? "").replace(/#([\da-f]{2})/giu, (_, h: string) => String.fromCharCode(Number.parseInt(h, 16)))));
    return bytes.inTexts([...stringsIn(text), ...(text.match(/%[^\r\n]*/gu) ?? [])]) || [...tags].some((t) => !TAGS.has(t) && said.named(t));
  }
  return bytes.inData(decoded) || (decoded.length < 4_000_000 && bytes.inTexts(stringsIn(latin1(decoded))));
}

/** What of one object, or of the file's trailer, says the words, by the key it stands under. */
function placesIn(doc: ObjectDoc, ref: ObjRef | null, said: Telling, bytes: InStreams): string[] {
  const out: string[] = [];
  const look = (v: PdfValue, key: string, of: string | null): void => {
    const s = v.t === "str" ? bytesOf(v) : null;
    const says = (t: string): boolean => (MADE_UP.has(key) && !(key === "T" && of === "mark") ? said.named(t) : said.all(t));
    // The names of a typeface's letters are no text, nor is what a signature is made of.
    if (s !== null && key !== "CharSet" && textsOf(s).some(says)) out.push(key);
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

/** Where a file has any of the words: the keys they stand under, each with its object, null for the trailer. `was`: a state it was made from, whose own places of them count for nothing. */
export function wordsLeft(doc: ObjectDoc, words: readonly string[], was: ObjectDoc | null = null): { readonly key: string; readonly ref: ObjRef | null }[] {
  const [said, bytes] = [new Telling(words.filter((w) => wordsOf(w).length > 0)), new InStreams(words)];
  if (!said.any) return [];
  const had = was === null || doc.revisions.length <= was.revisions.length ? 0 : was.revisions.length;
  const trailer = was === null ? placesIn(doc, null, said, bytes) : [];
  return [...trailer.map((key) => ({ key, ref: null })), ...doc.refs().flatMap((ref) => {
    if (doc.revisionOf(ref) < had) return [];
    const [now, before] = [doc.get(ref), was?.get(ref) ?? null];
    if (now !== null && before !== null && sameValue(now, before)) return [];
    const places = placesIn(doc, ref, said, bytes);
    return (places.length > 0 && was !== null && before !== null ? places.slice(placesIn(was, ref, said, bytes).length) : places).map((key) => ({ key, ref }));
  })];
}
