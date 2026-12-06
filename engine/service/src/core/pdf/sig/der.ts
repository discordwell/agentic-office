// A small reader of DER, and of the BER that some signers still write (indefinite lengths, constructed strings), for
// the CMS of a signature's /Contents. It reads; it never verifies a signature value.

export interface Der {
  /** The class bits and the tag number, as in the identifier octet: 0x30 SEQUENCE, 0xa0 [0] constructed. */
  readonly id: number;
  readonly constructed: boolean;
  /** The whole element, identifier to the end of its content. */
  readonly whole: Uint8Array;
  readonly content: Uint8Array;
}

export class DerError extends Error {
  override readonly name: string = "DerError";
}

const END_OF_CONTENTS = 0;

/** One element at `at`. Tags above 30 (long form) are read as their first identifier octet. */
export function readDer(bytes: Uint8Array, at = 0): Der {
  let p = at;
  const id = bytes[p++];
  if (id === undefined) throw new DerError(`no element at ${at}`);
  if ((id & 0x1f) === 0x1f) while (((bytes[p++] ?? 0) & 0x80) !== 0);
  const first = bytes[p++];
  if (first === undefined) throw new DerError(`no length at ${p - 1}`);
  const constructed = (id & 0x20) !== 0;
  if (first === 0x80) {
    if (!constructed) throw new DerError("an indefinite length on a primitive element");
    let q = p;
    while (bytes[q] !== END_OF_CONTENTS || bytes[q + 1] !== END_OF_CONTENTS) {
      if (q >= bytes.length) throw new DerError("an indefinite length with no end");
      q += readDer(bytes, q).whole.length;
    }
    return { id, constructed, whole: bytes.subarray(at, q + 2), content: bytes.subarray(p, q) };
  }
  let length = first;
  if (first > 0x80) {
    const n = first & 0x7f;
    if (n > 4) throw new DerError(`a length of ${n} octets`);
    length = 0;
    for (let k = 0; k < n; k++) length = length * 256 + (bytes[p++] ?? 0);
  }
  if (p + length > bytes.length) throw new DerError(`an element past the end at ${at}`);
  return {
    id,
    constructed,
    whole: bytes.subarray(at, p + length),
    content: bytes.subarray(p, p + length),
  };
}

/** The elements inside a constructed one. */
export function children(node: Der): Der[] {
  const out: Der[] = [];
  for (let p = 0; p < node.content.length;) {
    const kid = readDer(node.content, p);
    out.push(kid);
    p += kid.whole.length;
  }
  return out;
}

/** The nth child, or an error naming what was expected. */
export function child(node: Der, n: number, what: string): Der {
  const kid = children(node)[n];
  if (kid === undefined) throw new DerError(`no ${what}`);
  return kid;
}

/** An OBJECT IDENTIFIER's dotted form. */
export function oidOf(node: Der): string {
  if (node.id !== 0x06) throw new DerError(`an OID was expected, tag ${node.id}`);
  const b = node.content;
  const first = b[0] ?? 0;
  const parts = [
    Math.min(2, Math.floor(first / 40)),
    first - Math.min(2, Math.floor(first / 40)) * 40,
  ];
  let value = 0;
  for (let i = 1; i < b.length; i++) {
    value = value * 128 + ((b[i] ?? 0) & 0x7f);
    if (((b[i] ?? 0) & 0x80) === 0) {
      parts.push(value);
      value = 0;
    }
  }
  return parts.join(".");
}

/** An OCTET STRING's bytes, a constructed (BER) one joined. */
export function octets(node: Der): Uint8Array {
  if (!node.constructed) return node.content;
  const pieces = children(node).map(octets);
  const out = new Uint8Array(pieces.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of pieces) {
    out.set(p, at);
    at += p.length;
  }
  return out;
}

/** UTCTime (0x17) or GeneralizedTime (0x18) as ISO 8601; null for any other element. */
export function timeOf(node: Der): string | null {
  const text = new TextDecoder("latin1").decode(node.content);
  const m =
    node.id === 0x17
      ? /^(\d{2})(\d{2})(\d{2})(\d{2})(\d{2})(\d{2})?/u.exec(text)
      : node.id === 0x18
        ? /^(\d{4})(\d{2})(\d{2})(\d{2})(\d{2})(\d{2})?/u.exec(text)
        : null;
  if (m === null) return null;
  const [, y = "", mo, d, h, mi, s = "00"] = m;
  const year = node.id === 0x17 ? (Number(y) < 50 ? `20${y}` : `19${y}`) : y;
  return `${year}-${mo}-${d}T${h}:${mi}:${s}Z`;
}

/** A string type (UTF8String, PrintableString, IA5String, T61String, BMPString) as text. */
export function stringOf(node: Der): string {
  if (node.id === 0x1e) {
    let out = "";
    for (let i = 0; i + 1 < node.content.length; i += 2)
      out += String.fromCharCode(((node.content[i] ?? 0) << 8) | (node.content[i + 1] ?? 0));
    return out;
  }
  return new TextDecoder(node.id === 0x0c ? "utf-8" : "latin1").decode(node.content);
}

export const sameBytes = (a: Uint8Array, b: Uint8Array): boolean =>
  a.length === b.length && a.every((x, i) => x === b[i]);
