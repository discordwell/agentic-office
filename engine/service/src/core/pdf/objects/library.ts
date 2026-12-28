// The one importer of @cantoo/pdf-lib 2.11.1: it parses the members of object streams, and every body of a file
// whose chain needed repair, decodes stream data and serializes a written value. The load never passes `password` or
// `ignoreEncryption`, and it never sees an encrypted file's stored bytes: open.ts gives it the plain twin.
// Values leave this file as PdfValue, never as library objects.
import {
  decodePDFRawStream,
  ParseSpeeds,
  PDFArray,
  PDFBool,
  PDFContext,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFNull,
  PDFNumber,
  PDFRawStream,
  PDFRef,
  PDFString,
  type PDFObject,
} from "@cantoo/pdf-lib";
import { unzlibSync } from "fflate";
import { unpredict } from "./inflate.ts";
import { objRef, refParts, type PdfDict, type PdfValue } from "./value.ts";

/** Every object of a file by number and generation: as pdf-lib parsed them, where a number that is defined twice is the last one. */
export interface Bodies {
  /** Read by the core's own reader, each where its entry says (bodies.ts). */
  readonly own?: true;
  get(num: number, gen: number): PdfValue | null;
  /** Every object pdf-lib parsed, for a file whose chain needed repair. */
  refs(): readonly { readonly num: number; readonly gen: number }[];
  /** A stream's decoded data, its filters' indirect parameters resolved in this file, or the filter it cannot decode. */
  decode(
    stream: PdfValue & { t: "stream" },
  ): Uint8Array | { readonly refused: "filter"; readonly filter: string };
}

export async function parseBodies(bytes: Uint8Array): Promise<Bodies> {
  // Not forIncrementalUpdate, since we write nothing with it: it searches every object of the file for the one changed
  // each time an array we build takes an item.
  const doc = await PDFDocument.load(bytes, {
    preserveXFA: true,
    updateMetadata: false,
    parseSpeed: ParseSpeeds.Fastest,
  });
  const context = doc.context;
  const cache = new Map<string, PdfValue | null>();
  const lookup = (num: number, gen: number): PDFObject | undefined =>
    context.lookup(PDFRef.of(num, gen));
  return {
    get(num, gen) {
      const key = `${num} ${gen}`;
      if (!cache.has(key)) {
        const found = lookup(num, gen);
        cache.set(key, found === undefined ? null : valueOf(found, 0));
      }
      return cache.get(key) ?? null;
    },
    refs: () =>
      context
        .enumerateIndirectObjects()
        .map(([ref]) => ({ num: ref.objectNumber, gen: ref.generationNumber })),
    decode: (stream) =>
      unpacked(stream) ?? decodeStream(PDFRawStream.of(libDict(stream.v.dict, context), stream.v.raw)),
  };
}

/** A library object as a PdfValue; an object pdf-lib could not parse reads as null. */
function valueOf(obj: PDFObject, depth: number): PdfValue {
  if (depth > 100) throw new Error("objects nested past 100 levels");
  if (obj instanceof PDFRef) return { t: "ref", v: objRef(obj.objectNumber, obj.generationNumber) };
  if (obj instanceof PDFName) return { t: "name", v: obj.decodeText() };
  if (obj instanceof PDFNumber) return { t: "num", v: obj.asNumber() };
  if (obj instanceof PDFString || obj instanceof PDFHexString)
    return { t: "str", v: obj.asBytes() };
  if (obj instanceof PDFBool) return { t: "bool", v: obj.asBoolean() };
  if (obj instanceof PDFArray)
    return { t: "array", v: obj.asArray().map((x) => valueOf(x, depth + 1)) };
  if (obj instanceof PDFRawStream)
    return { t: "stream", v: { dict: dictValue(obj.dict, depth), raw: obj.contents } };
  if (obj instanceof PDFDict) return { t: "dict", v: dictValue(obj, depth) };
  return { t: "null", v: null };
}

function dictValue(dict: PDFDict, depth: number): PdfDict {
  return new Map(dict.entries().map(([k, v]) => [k.decodeText(), valueOf(v, depth + 1)] as const));
}

function decodeStream(
  stream: PDFRawStream,
): Uint8Array | { readonly refused: "filter"; readonly filter: string } {
  try {
    const data = decodePDFRawStream(stream).decode();
    const parms = stream.dict.lookup(PDFName.of("DecodeParms"));
    if (parms instanceof PDFArray) {
      const last = parms.asArray().at(-1);
      return last instanceof PDFDict ? unpredict(data, dictValue(last, 0)) : data;
    }
    return parms instanceof PDFDict ? unpredict(data, dictValue(parms, 0)) : data;
  } catch (error) {
    const filter = stream.dict.lookup(PDFName.of("Filter"));
    const names = filter instanceof PDFArray ? filter.asArray() : [filter];
    const named = names.map((n) => (n instanceof PDFName ? n.decodeText() : String(n))).join(", ");
    return { refused: "filter", filter: named === "" ? String(error) : named };
  }
}

/** A stream packed the usual way unpacked, some ten times as fast as pdf-lib does it; null for any other, and for one that is damaged. */
function unpacked({ v: { dict, raw } }: PdfValue & { t: "stream" }): Uint8Array | null {
  const [filter, parms] = [dict.get("Filter"), dict.get("DecodeParms")];
  if (filter?.t !== "name" || filter.v !== "FlateDecode" || (parms !== undefined && parms.t !== "dict" && parms.t !== "null")) return null;
  if (parms?.t === "dict" && [...parms.v.values()].some((v) => v.t !== "num")) return null;
  try {
    return unpredict(unzlibSync(raw), parms?.t === "dict" ? parms.v : null);
  } catch {
    return null;
  }
}

const SCRATCH = PDFContext.create();

/** A stream's decoded data with no file around it: crypt/objstm.ts reads an encrypted file's object streams with it. */
export const decodeAlone = (
  stream: PdfValue & { t: "stream" },
): Uint8Array | { readonly refused: "filter"; readonly filter: string } =>
  unpacked(stream) ?? decodeStream(PDFRawStream.of(libDict(stream.v.dict, SCRATCH), stream.v.raw));

/** The bytes of a value as the body of an indirect object. A stream's /Length is set to its data's length. */
export function serialize(value: PdfValue): Uint8Array {
  const obj = toLibrary(value, SCRATCH);
  const out = new Uint8Array(obj.sizeInBytes());
  obj.copyBytesInto(out, 0);
  return out;
}

// pdf-lib's PDFName.of decodes "#xx" in what it is given, so a literal "#" goes in as "#23".
const libName = (name: string): PDFName => PDFName.of(name.replaceAll("#", "#23"));

function toLibrary(value: PdfValue, context: PDFContext): PDFObject {
  switch (value.t) {
    case "null":
      return PDFNull;
    case "bool":
      return value.v ? PDFBool.True : PDFBool.False;
    case "num":
      return PDFNumber.of(value.v);
    case "name":
      return libName(value.v);
    case "str":
      return PDFString.of(literal(value.v));
    case "ref": {
      const { num, gen } = refParts(value.v);
      return PDFRef.of(num, gen);
    }
    case "array": {
      const array = PDFArray.withContext(context);
      for (const item of value.v) array.push(toLibrary(item, context));
      return array;
    }
    case "dict":
      return libDict(value.v, context);
    case "stream":
      return PDFRawStream.of(libDict(value.v.dict, context), value.v.raw);
  }
}

function libDict(dict: PdfDict, context: PDFContext): PDFDict {
  return PDFDict.fromMapWithContext(
    new Map([...dict].map(([k, v]) => [libName(k), toLibrary(v, context)])),
    context,
  );
}

const LITERAL_ESCAPES: Readonly<Record<number, string>> = {
  0x5c: "\\\\",
  0x28: "\\(",
  0x29: "\\)",
  0x0d: "\\r",
  0x0a: "\\n",
};

/** A literal string's text between its parentheses, one character per byte. */
function literal(bytes: Uint8Array): string {
  let out = "";
  for (const b of bytes) out += LITERAL_ESCAPES[b] ?? String.fromCharCode(b);
  return out;
}
