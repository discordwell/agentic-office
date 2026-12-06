// Which strings and streams of an object are encrypted (ISO 32000-1 7.6.1), for opening as the core reads and sealing
// as append writes. Never: the encryption dictionary's strings, a cross-reference stream, a signature dictionary's
// /Contents, or a member of an object stream, whose stream is encrypted once as a whole. A stream's own /Crypt filter
// names its method; with /EncryptMetadata false a metadata stream is plain; an embedded file takes /EFF.
import { pdfAesOpen, pdfAesSeal, pdfObjectKey } from "@agentic-office/crypto/pdf-standard";
import { arrayOf, dictOf, nameOf, type PdfDict, type PdfValue } from "../value.ts";
import type { Method, StandardR4 } from "./handler.ts";

/** One body opened, as prove.ts counts them. */
export interface Opened {
  readonly kind: "string" | "stream";
  readonly ok: boolean;
  /** A stream's first filter after any /Crypt one. */
  readonly filter: string | null;
  readonly data: Uint8Array;
}

type Body = (data: Uint8Array, kind: Opened["kind"], filter: string | null) => Uint8Array;
interface Pass {
  readonly h: StandardR4;
  readonly body: Body;
  /** Opening takes a stream's /Crypt filter off, since the opened data no longer needs it; sealing keeps it. */
  readonly opening: boolean;
}

const isSignature = (d: PdfDict): boolean => {
  const type = nameOf(d.get("Type"));
  return type === "Sig" || type === "DocTimeStamp";
};

const filtersOf = (d: PdfDict): readonly PdfValue[] => {
  const filter = d.get("Filter");
  return arrayOf(filter) ?? (filter === undefined ? [] : [filter]);
};

/** The filters and their parameters after the leading /Crypt one, in the single form when one is left. */
function withoutCrypt(d: PdfDict, filters: readonly PdfValue[]): PdfDict {
  const parmsValue = d.get("DecodeParms");
  const rest = filters.slice(1);
  const parms = (arrayOf(parmsValue) ?? []).slice(1);
  const dict = new Map(d);
  dict.delete("Filter");
  dict.delete("DecodeParms");
  const [only] = rest;
  if (only !== undefined) dict.set("Filter", rest.length === 1 ? only : { t: "array", v: rest });
  const [first] = parms;
  if (parms.some((p) => p.t !== "null"))
    dict.set(
      "DecodeParms",
      parms.length === 1 && first !== undefined ? first : { t: "array", v: parms },
    );
  return dict;
}

/** A stream's /Crypt filter names no filter of /CF: the file is damaged, and decrypt.ts shuts it. */
export class UnknownCryptFilter extends Error {}

/** The stream's method, and its dictionary without a leading /Crypt filter. */
function streamMethod(
  d: PdfDict,
  h: StandardR4,
): { readonly method: Method; readonly dict: PdfDict } {
  const filters = filtersOf(d);
  if (nameOf(filters[0]) === "Crypt") {
    const parmsValue = d.get("DecodeParms");
    const parms = dictOf(arrayOf(parmsValue)?.[0] ?? parmsValue);
    const name = nameOf(parms?.get("Name")) ?? "Identity";
    const method = h.named.get(name);
    if (method === undefined)
      throw new UnknownCryptFilter(`/Crypt names /${name}, which /CF lacks`);
    return { method, dict: withoutCrypt(d, filters) };
  }
  const type = nameOf(d.get("Type"));
  if (type === "Metadata" && !h.encryptMetadata) return { method: "none", dict: d };
  return { method: type === "EmbeddedFile" ? h.files : h.streams, dict: d };
}

function walk(value: PdfValue, pass: Pass, depth: number): PdfValue {
  if (depth > 100) throw new Error("objects nested past 100 levels");
  switch (value.t) {
    case "str":
      return pass.h.strings === "aes" ? { t: "str", v: pass.body(value.v, "string", null) } : value;
    case "array":
      return { t: "array", v: value.v.map((x) => walk(x, pass, depth + 1)) };
    case "dict":
      return { t: "dict", v: walkDict(value.v, pass, depth) };
    case "stream": {
      if (nameOf(value.v.dict.get("Type")) === "XRef") return value;
      const walked = walkDict(value.v.dict, pass, depth);
      const { method, dict } = streamMethod(walked, pass.h);
      const first = nameOf(filtersOf(dict)[0]);
      const raw = method === "aes" ? pass.body(value.v.raw, "stream", first) : value.v.raw;
      if (!pass.opening) return { t: "stream", v: { dict: walked, raw } };
      // The opened stream's /Length is its data's, as the twin writes it; the stored one counted the IV and padding.
      const opened = new Map(dict).set("Length", { t: "num", v: raw.length });
      return { t: "stream", v: { dict: opened, raw } };
    }
    case "null":
    case "bool":
    case "num":
    case "name":
    case "ref":
      return value;
  }
}

function walkDict(d: PdfDict, pass: Pass, depth: number): PdfDict {
  const sig = isSignature(d);
  return new Map(
    [...d].map(([k, v]) => [k, sig && k === "Contents" ? v : walk(v, pass, depth + 1)] as const),
  );
}

/** The object's value as plain data, and each body it opened; a body that does not open reads as no bytes. */
export function openObject(
  value: PdfValue,
  num: number,
  gen: number,
  h: StandardR4,
): { readonly value: PdfValue; readonly opened: readonly Opened[] } {
  if (num === h.dictNum) return { value, opened: [] };
  const key = pdfObjectKey(h.fileKey, num, gen);
  const opened: Opened[] = [];
  const body: Body = (data, kind, filter) => {
    if (data.length === 0) return data;
    const out = pdfAesOpen(key, data);
    opened.push({ kind, ok: out !== null, filter, data: out ?? new Uint8Array(0) });
    return out ?? new Uint8Array(0);
  };
  return { value: walk(value, { h, body, opening: true }, 0), opened };
}

/** The object's value as the file stores it under the file's key. */
export function sealObject(value: PdfValue, num: number, gen: number, h: StandardR4): PdfValue {
  if (num === h.dictNum) return value;
  const key = pdfObjectKey(h.fileKey, num, gen);
  return walk(value, { h, body: (data) => pdfAesSeal(key, data), opening: false }, 0);
}
