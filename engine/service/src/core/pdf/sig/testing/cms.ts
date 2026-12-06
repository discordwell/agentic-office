// CMS SignedData written by hand for the signature tests: the structure the digest check reads (RFC 5652, RFC 3161),
// with a messageDigest or a TSTInfo's messageImprint the test chooses. Nothing here signs: the core never verifies a
// signature value, so the signature octets are zeros.
const oidBytes = (oid: string): number[] => {
  const parts = oid.split(".").map(Number);
  const out = [(parts[0] ?? 0) * 40 + (parts[1] ?? 0)];
  for (const p of parts.slice(2)) {
    const groups: number[] = [];
    let v = p;
    do {
      groups.unshift(v & 0x7f);
      v = Math.floor(v / 128);
    } while (v > 0);
    out.push(...groups.map((g, i) => (i < groups.length - 1 ? g | 0x80 : g)));
  }
  return out;
};

export function tlv(tag: number, content: readonly number[]): number[] {
  const n = content.length;
  const length = n < 0x80 ? [n] : n < 0x100 ? [0x81, n] : [0x82, n >> 8, n & 0xff];
  return [tag, ...length, ...content];
}
const seq = (...items: readonly number[][]): number[] => tlv(0x30, items.flat());
const set = (...items: readonly number[][]): number[] => tlv(0x31, items.flat());
const oid = (o: string): number[] => tlv(0x06, oidBytes(o));
const octets = (b: Uint8Array): number[] => tlv(0x04, [...b]);
const int = (n: number): number[] => tlv(0x02, [n]);
const algorithm = (o: string): number[] => seq(oid(o), [0x05, 0x00]);
const utf8 = (s: string): number[] => tlv(0x0c, [...new TextEncoder().encode(s)]);

export const SHA1 = "1.3.14.3.2.26";
export const SHA256 = "2.16.840.1.101.3.4.2.1";

const certificate = (cn: string): number[] => {
  const name = seq(set(seq(oid("2.5.4.3"), utf8(cn))));
  const tbs = seq(
    tlv(0xa0, int(2)),
    int(7),
    algorithm("1.2.840.113549.1.1.11"),
    name,
    seq(),
    name,
    seq(),
  );
  return seq(tbs, algorithm("1.2.840.113549.1.1.11"), tlv(0x03, [0]));
};

/** A detached CMS whose one signer signed attributes holding `messageDigest`, by `digestOid`. */
export function detachedCms(o: {
  readonly digestOid: string;
  readonly messageDigest: Uint8Array;
  readonly signer?: string;
  readonly tst?: { readonly imprintOid: string; readonly imprint: Uint8Array };
}): Uint8Array {
  const signer = o.signer ?? "Test signer";
  const name = seq(set(seq(oid("2.5.4.3"), utf8(signer))));
  const attrs = tlv(0xa0, [
    ...seq(
      oid("1.2.840.113549.1.9.3"),
      set(oid(o.tst === undefined ? "1.2.840.113549.1.7.1" : "1.2.840.113549.1.9.16.1.4")),
    ),
    ...seq(oid("1.2.840.113549.1.9.4"), set(octets(o.messageDigest))),
  ]);
  const signerInfo = seq(
    int(1),
    seq(name, int(7)),
    algorithm(o.digestOid),
    attrs,
    algorithm("1.2.840.113549.1.1.1"),
    octets(new Uint8Array(4)),
  );
  const tst =
    o.tst === undefined
      ? null
      : seq(
          int(1),
          oid("1.2.3.4"),
          seq(algorithm(o.tst.imprintOid), octets(o.tst.imprint)),
          int(9),
          tlv(0x18, [...new TextEncoder().encode("20240111104627Z")]),
        );
  const encap =
    tst === null
      ? seq(oid("1.2.840.113549.1.7.1"))
      : seq(oid("1.2.840.113549.1.9.16.1.4"), tlv(0xa0, octets(Uint8Array.from(tst))));
  const signedData = seq(
    int(3),
    set(algorithm(o.digestOid)),
    encap,
    tlv(0xa0, certificate(signer)),
    set(signerInfo),
  );
  return Uint8Array.from(seq(oid("1.2.840.113549.1.7.2"), tlv(0xa0, signedData)));
}
