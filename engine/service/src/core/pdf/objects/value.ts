// A PDF value as parsed: plain data, never a library object, so swapping the parser changes this directory alone.
// Names are decoded (no slash, #xx resolved), strings are their bytes, and a dictionary keeps the file's key
// order.
import type { ObjRef } from "@agentic-office/types";

export type PdfDict = ReadonlyMap<string, PdfValue>;
export type PdfValue =
  | { readonly t: "null"; readonly v: null }
  | { readonly t: "bool"; readonly v: boolean }
  | { readonly t: "num"; readonly v: number }
  | { readonly t: "name"; readonly v: string }
  | { readonly t: "str"; readonly v: Uint8Array }
  | { readonly t: "ref"; readonly v: ObjRef }
  | { readonly t: "array"; readonly v: readonly PdfValue[] }
  | { readonly t: "dict"; readonly v: PdfDict }
  | { readonly t: "stream"; readonly v: { readonly dict: PdfDict; readonly raw: Uint8Array } };

export const PDF_NULL: PdfValue = { t: "null", v: null };

export const objRef = (num: number, gen: number): ObjRef => `${num} ${gen}` as ObjRef;

/** The object number and generation of a reference. */
export function refParts(ref: ObjRef): { readonly num: number; readonly gen: number } {
  const [num = "", gen = ""] = ref.split(" ");
  return { num: Number(num), gen: Number(gen) };
}

export const pdfBool = (v: boolean): PdfValue => ({ t: "bool", v });
export const pdfNum = (v: number): PdfValue => ({ t: "num", v });
export const pdfName = (v: string): PdfValue => ({ t: "name", v });
export const pdfStr = (v: Uint8Array): PdfValue => ({ t: "str", v });
export const pdfRef = (v: ObjRef): PdfValue => ({ t: "ref", v });
export const pdfArray = (v: readonly PdfValue[]): PdfValue => ({ t: "array", v });
/** A string of Latin-1 characters, one byte each. */
export const pdfLatin1 = (text: string): PdfValue =>
  pdfStr(Uint8Array.from(text, (c) => c.charCodeAt(0) & 0xff));

export function pdfDict(entries: Iterable<readonly [string, PdfValue]>): PdfValue {
  return { t: "dict", v: new Map(entries) };
}

export function pdfStream(dict: Iterable<readonly [string, PdfValue]>, raw: Uint8Array): PdfValue {
  return { t: "stream", v: { dict: new Map(dict), raw } };
}

/** A dictionary's entries, or a stream's: null for anything else. */
export function dictOf(value: PdfValue | null | undefined): PdfDict | null {
  if (value?.t === "dict") return value.v;
  if (value?.t === "stream") return value.v.dict;
  return null;
}

/** One key of a dictionary or of a stream's dictionary. */
export const keyOf = (value: PdfValue | null | undefined, key: string): PdfValue | null =>
  dictOf(value)?.get(key) ?? null;

export const numOf = (value: PdfValue | null | undefined): number | null =>
  value?.t === "num" ? value.v : null;
export const nameOf = (value: PdfValue | null | undefined): string | null =>
  value?.t === "name" ? value.v : null;
export const refOf = (value: PdfValue | null | undefined): ObjRef | null =>
  value?.t === "ref" ? value.v : null;
export const arrayOf = (value: PdfValue | null | undefined): readonly PdfValue[] | null =>
  value?.t === "array" ? value.v : null;
export const bytesOf = (value: PdfValue | null | undefined): Uint8Array | null =>
  value?.t === "str" ? value.v : null;

/** A dictionary with one key set, or taken out where `to` is null, the others kept in their order. */
export function withKey(value: PdfValue, key: string, to: PdfValue | null): PdfValue {
  const dict = dictOf(value);
  if (dict === null) throw new Error(`withKey: a ${value.t} has no keys`);
  const next = new Map(dict);
  if (to === null) next.delete(key);
  else next.set(key, to);
  return value.t === "stream"
    ? { t: "stream", v: { dict: next, raw: value.v.raw } }
    : { t: "dict", v: next };
}

const sameBytes = (a: Uint8Array, b: Uint8Array): boolean =>
  a.length === b.length && a.every((x, i) => x === b[i]);

/** Numbers within 1e-5 count as equal; a dictionary's key order does not count. */
export function sameValue(a: PdfValue, b: PdfValue): boolean {
  switch (a.t) {
    case "num":
      return b.t === "num" && Math.abs(a.v - b.v) <= 1e-5;
    case "str":
      return b.t === "str" && sameBytes(a.v, b.v);
    case "array":
      return (
        b.t === "array" && a.v.length === b.v.length && a.v.every((x, i) => sameItem(x, b.v[i]))
      );
    case "dict":
      return b.t === "dict" && sameDict(a.v, b.v);
    case "stream":
      return b.t === "stream" && sameDict(a.v.dict, b.v.dict) && sameBytes(a.v.raw, b.v.raw);
    case "null":
    case "bool":
    case "name":
    case "ref":
      return a.t === b.t && a.v === b.v;
  }
}

const sameItem = (a: PdfValue, b: PdfValue | undefined): boolean =>
  b !== undefined && sameValue(a, b);

function sameDict(a: PdfDict, b: PdfDict): boolean {
  if (a.size !== b.size) return false;
  for (const [k, v] of a) if (!sameItem(v, b.get(k))) return false;
  return true;
}

/** The keys whose values differ between two dictionaries, either side's own keys included. */
export function changedKeys(a: PdfDict, b: PdfDict): string[] {
  const keys = new Set([...a.keys(), ...b.keys()]);
  return [...keys].filter((k) => {
    const [x, y] = [a.get(k), b.get(k)];
    return x === undefined || y === undefined || !sameValue(x, y);
  });
}
