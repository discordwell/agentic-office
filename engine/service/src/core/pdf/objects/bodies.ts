// Every object of a file whose cross-reference is sound, read by the core's own reader where its entry says it stands: an
// object at its offset, a member of an object stream from the stream's data. The library that reads any other file takes
// the whole of it apart, streams and all, which on a file of some megabytes is most of what an open costs.
import { objectStreamMembers } from "./crypt/objstm.ts";
import { decodeAlone, type Bodies } from "./library.ts";
import { readIndirect } from "./syntax.ts";
import { dictOf, numOf, refOf, refParts, type PdfValue } from "./value.ts";
import type { XrefChain } from "./xref.ts";

/** Null where any object in use does not read so: the library then reads them all. */
export function ownBodies(bytes: Uint8Array, chain: XrefChain): Bodies | null {
  const values = new Map<number, PdfValue>();
  const members = new Map<number, ReadonlyMap<number, PdfValue>>();
  const reading = new Set<number>();
  const read = (num: number): PdfValue | null => {
    const known = values.get(num);
    const entry = chain.live.get(num)?.entry;
    if (known !== undefined || entry === undefined) return known ?? null;
    if (reading.has(num)) throw new Error(`object ${num} is needed to read itself`);
    reading.add(num);
    let value: PdfValue | undefined;
    if (entry.kind === "n")
      value = readIndirect(bytes, entry.at, (length) => {
        const ref = refOf(length);
        return ref === null ? null : numOf(read(refParts(ref).num));
      }).value;
    else {
      const stream = members.has(entry.stream) ? null : read(entry.stream);
      if (stream?.t === "stream") members.set(entry.stream, objectStreamMembers(resolved(stream)));
      value = members.get(entry.stream)?.get(num);
    }
    if (value === undefined) throw new Error(`object ${num} is not in its stream`);
    reading.delete(num);
    values.set(num, value);
    return value;
  };
  /** The stream with what tells how to unpack it standing in its own dictionary. */
  const resolved = (stream: PdfValue & { t: "stream" }): PdfValue & { t: "stream" } => {
    const direct = (v: PdfValue): PdfValue => {
      const ref = refOf(v);
      const at = ref === null ? v : (read(refParts(ref).num) ?? { t: "null" as const, v: null });
      if (at.t === "array") return { t: "array", v: at.v.map(direct) };
      const dict = at.t === "dict" ? dictOf(at) : null;
      return dict === null ? at : { t: "dict", v: new Map([...dict].map(([k, x]) => [k, x.t === "ref" ? (read(refParts(x.v).num) ?? x) : x])) };
    };
    const told = ["Filter", "DecodeParms"].flatMap((k) => {
      const v = stream.v.dict.get(k);
      return v === undefined ? [] : [[k, direct(v)] as const];
    });
    return told.length === 0 ? stream : { t: "stream", v: { dict: new Map([...stream.v.dict, ...told]), raw: stream.v.raw } };
  };
  try {
    for (const num of chain.live.keys()) read(num);
  } catch {
    return null;
  }
  return {
    own: true,
    get: (num) => values.get(num) ?? null,
    refs: () => [...chain.live].map(([num, { entry }]) => ({ num, gen: entry.kind === "n" ? entry.gen : 0 })),
    decode: (stream) => decodeAlone(resolved(stream)),
  };
}
