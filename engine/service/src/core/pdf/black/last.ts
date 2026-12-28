// The last look at a file that goes out, whatever was done to it before: whether some words stand in it still, in a
// string or a name of any object, or in any stream unpacked, as somebody finds them who searches the bytes. It knows
// nothing of how they were taken out, so that no fault of that can hide itself.
import type { ObjRef } from "@agentic-office/types";
import { bytesOf, dictOf, nameOf, sameValue, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { textString } from "../read/values.ts";
import { Telling, wordsOf } from "./telling.ts";

/** Dictionaries whose keys the file's own maker named: the states of a button, the resources of a page. */
const FREE_KEYS: ReadonlySet<string> = new Set(["N", "D", "R", "XObject", "Font", "ExtGState", "ColorSpace", "Pattern", "Shading", "Properties", "Colorants", "Dests"]);
/** Entries whose name is one of these. */
const FREE_NAMES: ReadonlySet<string> = new Set(["AS", "V", "DV"]);
/** Streams that hold no text of the file's own, but a typeface's or a colour's. */
const isMadeOf = (d: ReadonlyMap<string, PdfValue>): boolean => ["Length1", "Length2", "Length3", "FunctionType", "N"].some((k) => d.has(k)) || ["Type1C", "CIDFontType0C", "OpenType"].includes(nameOf(d.get("Subtype")) ?? "");
/** Fewer letters are found in bytes that say something else. */
const LEAST = 4;

/** The words as bytes have them: a letter a byte, or two of them for a letter. */
class InBytes {
  private readonly words: RegExp | null;
  constructor(all: readonly string[]) {
    const ways = all.map((w) => w.match(/[\p{L}\p{M}]+|\p{N}+/gu) ?? []).filter((w) => w.join("").length >= LEAST);
    this.words = ways.length === 0 ? null : new RegExp(`(?<![\\p{L}\\p{N}])(?:${ways.map((w) => w.join("[^\\p{L}\\p{N}]*")).join("|")})(?![\\p{L}\\p{N}])`, "iu");
  }

  /** `drawn`: what a page is drawn with, where only strings and remarks say something. */
  in(data: Uint8Array, drawn: boolean): boolean {
    const { words } = this;
    if (words === null) return false;
    const text = new TextDecoder("latin1").decode(data);
    const hex = text.length > 4_000_000 ? [] : [...text.matchAll(/<([\da-f\s]{8,})>/giu)].map((m) => (m[1] ?? "").replace(/\s/gu, "").replace(/../gu, (h) => String.fromCharCode(Number.parseInt(h, 16))));
    const own = drawn ? [...text.matchAll(/\((?:[^\\()]|\\[\s\S])*\)|%[^\r\n]*/gu)].map((m) => m[0]) : [text];
    return [...own, ...hex].some((t) => words.test(t) || (t.includes("\0") && words.test(t.replaceAll("\0", ""))));
  }
}

/** What of one object says the words, by the key it stands under. */
function placesIn(doc: ObjectDoc, ref: ObjRef, said: Telling, bytes: InBytes): string[] {
  const out: string[] = [];
  const look = (v: PdfValue, key: string): void => {
    const s = v.t === "str" ? bytesOf(v) : null;
    // The names of a typeface's letters are no text, nor is what a signature is made of.
    if (s !== null && key !== "CharSet" && (said.all(textString(s)) || said.all(new TextDecoder("utf-8").decode(s)))) out.push(key);
    else if (v.t === "name" && FREE_NAMES.has(key) && said.all(v.v)) out.push(key);
    else if (v.t === "array") {
      const [kind, colour] = v.v;
      if (["Separation", "DeviceN"].includes(nameOf(kind) ?? "") && colour !== undefined && (colour.t === "array" ? colour.v : [colour]).some((c) => said.all(nameOf(c) ?? ""))) out.push("Separation");
      for (const x of v.v) look(x, key);
    } else {
      const d = dictOf(v);
      for (const [k, x] of d ?? []) {
        if (FREE_KEYS.has(key) && said.all(k)) out.push(key);
        if (!(k === "Contents" && d?.has("ByteRange") === true)) look(x, k);
      }
    }
  };
  const v = doc.get(ref);
  if (v === null || ["XRef", "ObjStm"].includes(nameOf(dictOf(v)?.get("Type")) ?? "")) return out;
  look(v, "");
  if (v.t !== "stream" || isMadeOf(v.v.dict)) return out;
  const kind = nameOf(v.v.dict.get("Subtype")) ?? nameOf(v.v.dict.get("Type"));
  // Of a picture the points are no text, but a photograph has remarks of its own beside them.
  const data = kind === "Image" ? null : doc.decoded(ref);
  if (kind === "Image" && !/^(?:DCT|JPX)/u.test(nameOf(v.v.dict.get("Filter")) ?? "")) return out;
  const text = data instanceof Uint8Array ? data : v.v.raw;
  // What draws a page has no name of its own.
  const drawn = kind === "Form" || v.v.dict.has("PatternType") || (kind === null && /(?:^|\s)(?:BT|Do|re|cm|BMC|BDC)\s/u.test(new TextDecoder("latin1").decode(text.subarray(0, 4000))));
  if (!new TextDecoder("latin1").decode(text.subarray(0, 4000)).includes("begincmap") && bytes.in(text, drawn)) out.push("stream");
  return out;
}

/** Where a file has any of the words, by the keys they stand under. `was`: a state it was made from, whose own places of them count for nothing. */
export function wordsLeft(doc: ObjectDoc, words: readonly string[], was: ObjectDoc | null = null): string[] {
  const [said, bytes] = [new Telling(words.filter((w) => wordsOf(w).length > 0)), new InBytes(words)];
  if (!said.any) return [];
  const had = was === null || doc.revisions.length <= was.revisions.length ? 0 : was.revisions.length;
  return doc.refs().flatMap((ref) => {
    if (doc.revisionOf(ref) < had) return [];
    const [now, before] = [doc.get(ref), was?.get(ref) ?? null];
    if (now !== null && before !== null && sameValue(now, before)) return [];
    const places = placesIn(doc, ref, said, bytes);
    return places.length > 0 && was !== null && before !== null ? places.slice(placesIn(was, ref, said, bytes).length) : places;
  });
}
