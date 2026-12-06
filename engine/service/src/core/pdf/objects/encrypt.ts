// The /Encrypt check: the core's own reader finds the encryption dictionary before any engine or library sees
// the bytes. crypt/handler.ts decides from it whether the file opens.
import { Cursor, indexOf, latin1Bytes, readIndirect, readValue } from "./syntax.ts";
import { dictOf, nameOf, numOf, refParts, type PdfDict, type PdfValue } from "./value.ts";
import type { XrefChain } from "./xref.ts";

/** /Filter, /R and /P as stored, 0 where the dictionary has none; the dictionary, null where it cannot be read. */
export interface Encryption {
  readonly handler: string;
  readonly revision: number;
  readonly permissions: number;
  readonly dict: PdfDict | null;
  /** The dictionary's object number, whose strings are never encrypted; null for a direct dictionary. */
  readonly num: number | null;
}

const ENCRYPT = latin1Bytes("/Encrypt");

export function encryptionOf(bytes: Uint8Array, chain: XrefChain): Encryption | null {
  const named = chain.trailer.get("Encrypt") ?? (chain.repaired ? scanned(bytes) : undefined);
  if (named === undefined || named.t === "null") return null;
  const num = named.t === "ref" ? refParts(named.v).num : null;
  const dict = dictOf(named) ?? (num === null ? null : resolve(bytes, chain, num));
  return {
    handler: nameOf(dict?.get("Filter")) ?? "unknown",
    revision: numOf(dict?.get("R")) ?? 0,
    permissions: numOf(dict?.get("P")) ?? 0,
    dict,
    num,
  };
}

/** The encryption dictionary named by reference; it may not sit in an object stream (ISO 32000-2 7.5.7). */
function resolve(bytes: Uint8Array, chain: XrefChain, num: number): PdfDict | null {
  const entry = chain.live.get(num)?.entry;
  const at = entry?.kind === "n" ? entry.at : headerOf(bytes, num);
  if (at === null) return null;
  try {
    return dictOf(readIndirect(bytes, at).value);
  } catch {
    return null;
  }
}

/** Where a chain could not be walked: the first "/Encrypt" that a dictionary or a reference follows. */
function scanned(bytes: Uint8Array): PdfValue | undefined {
  for (let at = indexOf(bytes, ENCRYPT); at >= 0; at = indexOf(bytes, ENCRYPT, at + 1)) {
    const c = new Cursor(bytes, at + ENCRYPT.length);
    const after = bytes[c.at];
    if (
      after !== undefined &&
      after !== 0x20 &&
      after !== 0x0a &&
      after !== 0x0d &&
      after !== 0x3c &&
      after !== 0x09
    )
      continue;
    try {
      const value = readValue(c);
      if (value.t === "ref" || value.t === "dict") return value;
    } catch {
      continue;
    }
  }
  return undefined;
}

/** The offset of the last "num g obj" header in the file, for a file whose chain was repaired. */
function headerOf(bytes: Uint8Array, num: number): number | null {
  const needle = latin1Bytes(`${num} `);
  let found: number | null = null;
  for (let at = indexOf(bytes, needle); at >= 0; at = indexOf(bytes, needle, at + 1)) {
    const before = bytes[at - 1];
    if (before !== undefined && before >= 0x30 && before <= 0x39) continue;
    const c = new Cursor(bytes, at);
    if (c.integer() === num && c.integer() !== null && c.keyword("obj")) found = at;
  }
  return found;
}
