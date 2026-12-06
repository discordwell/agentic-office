// An encrypted file read as the core reads it: every object in use, at the offset its chain entry gives, opened with
// its own key, an object stream's members from the opened stream; then the plain twin that PDFium, PDF.js and pdf-lib
// get in its place: the same objects under the same numbers, no /Encrypt, one revision.
import {
  permitsOf,
  type PdfEncryptedCase,
  type PdfEncryption,
} from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { rewriteFile } from "../rewrite.ts";
import { readIndirect } from "../syntax.ts";
import { nameOf, numOf, objRef, refOf, refParts, type PdfValue } from "../value.ts";
import type { XrefChain } from "../xref.ts";
import { openObject, type Opened, UnknownCryptFilter } from "./bodies.ts";
import type { StandardR4 } from "./handler.ts";
import { objectStreamMembers } from "./objstm.ts";
import { provesKey } from "./prove.ts";

export interface Decrypted {
  readonly handler: StandardR4;
  readonly encryption: PdfEncryption;
  /** Every object in use by number, its strings and stream data opened. */
  readonly values: ReadonlyMap<number, PdfValue>;
  readonly twin: Uint8Array;
}

function readAll(
  bytes: Uint8Array,
  chain: XrefChain,
  h: StandardR4,
): { values: Map<number, PdfValue>; opened: Opened[] } {
  const values = new Map<number, PdfValue>();
  const openedBy = new Map<number, readonly Opened[]>();
  const reading = new Set<number>();
  const streams = new Map<number, Map<number, PdfValue>>();
  const read = (num: number): PdfValue | null => {
    const known = values.get(num);
    if (known !== undefined || reading.has(num)) return known ?? null;
    const entry = chain.live.get(num)?.entry;
    if (entry === undefined) return null;
    reading.add(num);
    try {
      if (entry.kind === "c") {
        let members = streams.get(entry.stream);
        if (members === undefined) {
          const stream = read(entry.stream);
          members = stream?.t === "stream" ? objectStreamMembers(stream) : new Map();
          streams.set(entry.stream, members);
        }
        const member = members.get(num);
        if (member !== undefined) values.set(num, member);
        return member ?? null;
      }
      const stored = readIndirect(bytes, entry.at, (length) => {
        const ref = refOf(length);
        return ref === null ? null : numOf(read(refParts(ref).num));
      }).value;
      const { value, opened } = openObject(stored, num, entry.gen, h);
      values.set(num, value);
      openedBy.set(num, opened);
      return value;
    } catch (error) {
      if (error instanceof UnknownCryptFilter) throw error;
      return null;
    } finally {
      reading.delete(num);
    }
  };
  const nums = [...chain.live.keys()].sort((a, b) => a - b);
  for (const num of nums) read(num);
  return { values, opened: nums.flatMap((n) => openedBy.get(n) ?? []) };
}

const NOT_IN_TWIN = new Set(["XRef", "ObjStm"]);

/**
 * The file read with the empty user password's key, or why it stays shut: `user_password` when its bodies do not
 * accept that key (prove.ts), `damaged` when a stream's /Crypt filter names no filter of /CF.
 */
export function decryptFile(
  bytes: Uint8Array,
  chain: XrefChain,
  h: StandardR4,
): Decrypted | PdfEncryptedCase {
  let read: ReturnType<typeof readAll>;
  try {
    read = readAll(bytes, chain, h);
  } catch (error) {
    if (error instanceof UnknownCryptFilter) return "damaged";
    throw error;
  }
  const { values, opened } = read;
  if (!provesKey(opened)) return "user_password";
  const keep = new Set<ObjRef>();
  for (const [num, value] of values) {
    const entry = chain.live.get(num)?.entry;
    const type = value.t === "stream" ? nameOf(value.v.dict.get("Type")) : null;
    if (entry === undefined || num === h.dictNum || (type !== null && NOT_IN_TWIN.has(type)))
      continue;
    keep.add(objRef(num, entry.kind === "n" ? entry.gen : 0));
  }
  const twin = rewriteFile(bytes, chain, (ref) => values.get(refParts(ref).num) ?? null, keep, []);
  return {
    handler: h,
    encryption: {
      handler: "Standard",
      revision: 4,
      strings: h.strings === "aes" ? "aes128" : "none",
      streams: h.streams === "aes" ? "aes128" : "none",
      metadata: h.encryptMetadata ? "encrypted" : "plain",
      permissions: h.permissions,
      permits: permitsOf(h.permissions),
    },
    values,
    twin,
  };
}
