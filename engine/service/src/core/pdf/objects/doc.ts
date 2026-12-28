// An ObjectDoc: the chain says which objects are in use and where. An object its chain places at a byte offset is
// read there by the core's own reader, as PDFium and qpdf read it, so a stray definition after the last section is
// never the current one; an object stream's members are pdf-lib's. Where the chain needed repair, what pdf-lib found
// by its scan of the file stands in for the chain's entries. An encrypted file's objects are crypt/decrypt.ts's,
// opened as read, and pdf-lib parsed only its plain twin.
import type { ObjRef } from "@agentic-office/types";
import { appendUpdate, type Placed } from "./append.ts";
import type { Decrypted } from "./crypt/decrypt.ts";
import { sealObject } from "./crypt/bodies.ts";
import type { ObjectDoc } from "./layer.ts";
import type { Bodies } from "./library.ts";
import { rewriteFile } from "./rewrite.ts";
import { readIndirect } from "./syntax.ts";
import { numOf, objRef, refOf, refParts, type PdfValue } from "./value.ts";
import type { XrefChain } from "./xref.ts";

export function objectDoc(
  bytes: Uint8Array,
  chain: XrefChain,
  bodies: Bodies,
  decrypted: Decrypted | null = null,
): ObjectDoc {
  const inUse = (ref: ObjRef): boolean => {
    const { num, gen } = refParts(ref);
    if (chain.repaired) return bodies.get(num, gen) !== null;
    const entry = chain.live.get(num)?.entry;
    return entry !== undefined && (entry.kind === "n" ? entry.gen : 0) === gen;
  };
  const read = new Map<number, PdfValue>();
  const reading = new Set<number>();
  /** The body at the object's own offset; pdf-lib's where the core's reader cannot read it or a /Length loops. */
  const atOffset = (num: number, gen: number, at: number): PdfValue | null => {
    const known = read.get(num);
    if (known !== undefined) return known;
    if (reading.has(num)) return bodies.get(num, gen);
    reading.add(num);
    let value: PdfValue | null;
    try {
      value = readIndirect(bytes, at, (length) => {
        const ref = refOf(length);
        return ref === null ? null : numOf(get(ref));
      }).value;
    } catch {
      value = bodies.get(num, gen);
    } finally {
      reading.delete(num);
    }
    if (value !== null) read.set(num, value);
    return value;
  };
  // A file's objects are asked for again and again, each by a reference that is a text.
  const known = new Map<ObjRef, PdfValue | null>();
  const get = (ref: ObjRef): PdfValue | null => {
    const had = known.get(ref);
    if (had !== undefined) return had;
    const value = found(ref);
    if (reading.size === 0) known.set(ref, value);
    return value;
  };
  const found = (ref: ObjRef): PdfValue | null => {
    if (!inUse(ref)) return null;
    const { num, gen } = refParts(ref);
    if (decrypted !== null) return decrypted.values.get(num) ?? null;
    const entry = chain.repaired ? undefined : chain.live.get(num)?.entry;
    return entry?.kind === "n" && bodies.own !== true ? atOffset(num, gen, entry.at) : bodies.get(num, gen);
  };
  /** An encrypted file's object sealed under its key as written; a plain file's as it is. */
  const seal =
    decrypted === null
      ? null
      : (p: Placed): PdfValue => sealObject(p.value, p.num, p.gen, decrypted.handler);
  const stream = (ref: ObjRef): PdfValue & { t: "stream" } => {
    const value = get(ref);
    if (value?.t !== "stream") throw new Error(`object ${ref} is not a stream`);
    return value;
  };
  return {
    bytes,
    plain: decrypted?.twin ?? bytes,
    encryption: decrypted?.encryption ?? null,
    sealed: seal,
    trailer: { t: "dict", v: chain.trailer },
    revisions: chain.revisions,
    xref: {
      last: chain.sections[0]?.form ?? "table",
      repaired: chain.repaired,
      linearized: chain.linearized,
      startxref: chain.startxref,
      size: chain.size,
      problems: chain.problems,
    },
    refs: () =>
      chain.repaired
        ? bodies.refs().map((r) => objRef(r.num, r.gen))
        : [...chain.live].map(([num, { entry }]) =>
            objRef(num, entry.kind === "n" ? entry.gen : 0),
          ),
    get,
    revisionOf(ref) {
      if (!inUse(ref)) return -1;
      const section = chain.live.get(refParts(ref).num)?.section;
      return section === undefined ? -1 : (chain.sectionRevision[section] ?? -1);
    },
    raw: (ref) => stream(ref).v.raw,
    decoded: (ref) => bodies.decode(stream(ref)),
    append: (changes, fresh) => appendUpdate(bytes, chain, changes, seal, fresh),
    rewrite: (keep, changes) => rewriteFile(bytes, chain, get, keep, changes, seal),
  };
}

/** The reference the k-th "new" change of an update takes (layer.ts, ObjectChange). */
export const newRef = (doc: ObjectDoc, k: number): ObjRef => objRef(doc.xref.size + k, 0);
