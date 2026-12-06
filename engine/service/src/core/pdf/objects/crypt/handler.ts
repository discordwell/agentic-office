// Which encrypted files open (ISO 32000-1 7.6.1 to 7.6.5): the standard handler at /V 4 /R 4 whose crypt filters
// are AESV2 or Identity. Every other encrypted file keeps its case. The file key comes from the empty user password
// through kernel/crypto; prove.ts decides whether the file accepts it.
import type { PdfEncryptedCase } from "@agentic-office/contracts";
import { pdfFileKey } from "@agentic-office/crypto/pdf-standard";
import type { Encryption } from "../encrypt.ts";
import { arrayOf, bytesOf, dictOf, nameOf, numOf, type PdfDict, type PdfValue } from "../value.ts";

/** How one class of bodies is stored: AES-128-CBC under the object's key, or as it is. */
export type Method = "aes" | "none";

export interface StandardR4 {
  readonly fileKey: Uint8Array;
  readonly strings: Method;
  readonly streams: Method;
  /** /EFF: embedded file streams. */
  readonly files: Method;
  /** The /CF filters a stream's own /Crypt filter may name, with /Identity. */
  readonly named: ReadonlyMap<string, Method>;
  readonly encryptMetadata: boolean;
  /** The encryption dictionary's object number: its strings are never encrypted. */
  readonly dictNum: number | null;
  readonly permissions: number;
}

export type HandlerRead =
  | { readonly ok: true; readonly handler: StandardR4 }
  | { readonly ok: false; readonly case: PdfEncryptedCase };

const ORDER: readonly PdfEncryptedCase[] = ["rc4", "revision", "handler", "damaged"];

/** What a named crypt filter does, or why the file stays shut. */
function filterMethod(name: string, cf: PdfDict | null): Method | PdfEncryptedCase {
  if (name === "Identity") return "none";
  const filter = dictOf(cf?.get(name));
  if (filter === null) return "damaged";
  const cfm = nameOf(filter.get("CFM")) ?? "None";
  if (cfm === "AESV2") return "aes";
  if (cfm === "V2") return "rc4";
  return cfm === "AESV3" ? "revision" : "handler";
}

/** The case a /V and /R give before any crypt filter is read, or null for /V 4 /R 4. */
function versionCase(v: number, r: number): PdfEncryptedCase | null {
  if (v === 5 || r === 5 || r === 6) return "revision";
  if (v === 1 || v === 2 || v === 3 || ((v === 0 || v === 4) && (r === 2 || r === 3))) return "rc4";
  if (v === 0) return "handler";
  return v === 4 && r === 4 ? null : "revision";
}

const enough = (s: Uint8Array | null): s is Uint8Array => s !== null && s.length >= 32;

type Filters = Pick<StandardR4, "streams" | "strings" | "files" | "named">;

/**
 * /StmF, /StrF and /EFF, each defaulting as 7.6.5 says, and every /CF filter, since a stream's own /Crypt may name
 * any of them: one filter that is not AESV2 or Identity keeps the whole file shut.
 */
function filtersOf(dict: PdfDict): Filters | PdfEncryptedCase {
  const cf = dictOf(dict.get("CF"));
  const stm = nameOf(dict.get("StmF")) ?? "Identity";
  const str = nameOf(dict.get("StrF")) ?? "Identity";
  const eff = nameOf(dict.get("EFF")) ?? stm;
  const named = new Map<string, Method>([["Identity", "none"]]);
  const cases = new Set<PdfEncryptedCase>();
  for (const name of [stm, str, eff, ...(cf?.keys() ?? [])]) {
    const m = filterMethod(name, cf);
    if (m === "aes" || m === "none") named.set(name, m);
    else cases.add(m);
  }
  const worst = ORDER.find((c) => cases.has(c));
  if (worst !== undefined) return worst;
  const method = (name: string): Method => (named.get(name) === "aes" ? "aes" : "none");
  return { streams: method(stm), strings: method(str), files: method(eff), named };
}

export function standardHandler(enc: Encryption, id: PdfValue | null): HandlerRead {
  const dict = enc.dict;
  if (dict === null) return { ok: false, case: "damaged" };
  if (nameOf(dict.get("Filter")) !== "Standard") return { ok: false, case: "handler" };
  const early = versionCase(numOf(dict.get("V")) ?? 0, numOf(dict.get("R")) ?? 0);
  if (early !== null) return { ok: false, case: early };
  const owner = bytesOf(dict.get("O"));
  const p = numOf(dict.get("P"));
  if (!enough(owner) || !enough(bytesOf(dict.get("U"))) || p === null)
    return { ok: false, case: "damaged" };
  const filters = filtersOf(dict);
  if (typeof filters === "string") return { ok: false, case: filters };
  const em = dict.get("EncryptMetadata");
  const encryptMetadata = em?.t !== "bool" || em.v;
  const first = bytesOf(arrayOf(id)?.[0]) ?? new Uint8Array(0);
  return {
    ok: true,
    handler: {
      fileKey: pdfFileKey({ owner, permissions: p, id: first, encryptMetadata }),
      ...filters,
      encryptMetadata,
      dictNum: enc.num,
      permissions: p,
    },
  };
}
