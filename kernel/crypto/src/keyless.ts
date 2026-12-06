// Content hashing, the one operation of the crypto kernel the engine uses besides the PDF standard handler: a
// digest of bytes written as "<alg>:<hex>".
import { createHash } from "node:crypto";

declare const digestBrand: unique symbol;
export type Digest = string & { readonly [digestBrand]: true };

export function digest(alg: "sha256" | "sha384", data: Uint8Array): Digest {
  return `${alg}:${createHash(alg).update(data).digest("hex")}` as Digest;
}
