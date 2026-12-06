// The digest check: the bytes a signature's /ByteRange names, digested through kernel/crypto, against what the signer
// signed. An RFC 3161 document timestamp holds the range's digest in its TSTInfo's messageImprint, since its
// messageDigest is the TSTInfo's own; every other CMS subfilter holds it in the signed messageDigest. kernel/crypto
// digests SHA-256 and SHA-384 only, so any other algorithm, and a signature with no CMS, is not_checked. The core says
// intact, never valid: a check of the signature value and the signer's trust is for a host to supply.
import { digest } from "@agentic-office/crypto/keyless";
import { readCms, OID, type CmsRead } from "./cms.ts";

export type DigestVerdict = "intact" | "broken" | "not_checked";

const ALGORITHMS: Readonly<Record<string, "sha256" | "sha384">> = {
  [OID.sha256]: "sha256",
  [OID.sha384]: "sha384",
};

/** The two segments of a four-number range, joined; null when the range is not two segments inside the file. */
export function rangeBytes(bytes: Uint8Array, range: readonly number[]): Uint8Array | null {
  const [a, b, c, d] = range;
  if (
    range.length !== 4 ||
    a === undefined ||
    b === undefined ||
    c === undefined ||
    d === undefined
  )
    return null;
  if (a < 0 || b < 0 || c < a + b || d < 0 || c + d > bytes.length) return null;
  const out = new Uint8Array(b + d);
  out.set(bytes.subarray(a, a + b), 0);
  out.set(bytes.subarray(c, c + d), b);
  return out;
}

const hex = (b: Uint8Array): string =>
  Array.from(b, (x) => x.toString(16).padStart(2, "0")).join("");

/** What the range must digest to, by which algorithm: the imprint for a timestamp, else the signed messageDigest. */
function expected(
  cms: CmsRead,
  subFilter: string,
): { readonly alg: string; readonly value: Uint8Array } | null {
  if (subFilter === "ETSI.RFC3161")
    return cms.timestamp === null
      ? null
      : { alg: cms.timestamp.digest, value: cms.timestamp.imprint };
  return cms.messageDigest === null ? null : { alg: cms.digest, value: cms.messageDigest };
}

export interface DigestRead {
  readonly verdict: DigestVerdict;
  /** Why it is not_checked, or which algorithm judged it. */
  readonly detail: string;
  readonly cms: CmsRead | null;
}

export function checkDigest(
  bytes: Uint8Array,
  range: readonly number[],
  subFilter: string,
  contents: Uint8Array | null,
): DigestRead {
  if (subFilter === "adbe.x509.rsa_sha1" || contents === null)
    return { verdict: "not_checked", detail: "no CMS to read", cms: null };
  let cms: CmsRead | null;
  try {
    cms = readCms(contents);
  } catch (error) {
    return {
      verdict: "not_checked",
      detail: `the CMS does not parse: ${String(error)}`,
      cms: null,
    };
  }
  if (cms === null)
    return { verdict: "not_checked", detail: "the contents hold no SignedData", cms: null };
  const want = expected(cms, subFilter);
  if (want === null) return { verdict: "not_checked", detail: "no signed digest to compare", cms };
  const alg = ALGORITHMS[want.alg];
  if (alg === undefined)
    return { verdict: "not_checked", detail: `digest algorithm ${want.alg}`, cms };
  const signed = rangeBytes(bytes, range);
  if (signed === null)
    return { verdict: "broken", detail: "the byte range is not inside the file", cms };
  const same = digest(alg, signed) === `${alg}:${hex(want.value)}`;
  return { verdict: same ? "intact" : "broken", detail: alg, cms };
}
