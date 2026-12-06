// What the digest check and the signer's name need from a signature's CMS SignedData (RFC 5652): the signer's
// digest algorithm, its signed messageDigest and signingTime, an RFC 3161 TSTInfo's messageImprint and genTime,
// and the signer certificate's subject common name. Nothing here verifies a signature value.
import {
  child,
  children,
  oidOf,
  octets,
  readDer,
  sameBytes,
  stringOf,
  timeOf,
  type Der,
} from "./der.ts";

export const OID = {
  signedData: "1.2.840.113549.1.7.2",
  tstInfo: "1.2.840.113549.1.9.16.1.4",
  messageDigest: "1.2.840.113549.1.9.4",
  signingTime: "1.2.840.113549.1.9.5",
  commonName: "2.5.4.3",
  sha1: "1.3.14.3.2.26",
  sha256: "2.16.840.1.101.3.4.2.1",
  sha384: "2.16.840.1.101.3.4.2.2",
  sha512: "2.16.840.1.101.3.4.2.3",
} as const;

export interface CmsRead {
  /** The signer's digest algorithm, as an OID. */
  readonly digest: string;
  /** The signed attributes' messageDigest; null when the signer signed no attributes. */
  readonly messageDigest: Uint8Array | null;
  readonly signingTime: string | null;
  /** An RFC 3161 token's TSTInfo. */
  readonly timestamp: {
    readonly digest: string;
    readonly imprint: Uint8Array;
    readonly genTime: string | null;
  } | null;
  /** The signer certificate's subject CN. */
  readonly signer: string | null;
}

const algorithm = (alg: Der): string => oidOf(child(alg, 0, "algorithm OID"));

/** A Name's first commonName (RFC 5280 4.1.2.4). */
function commonName(name: Der): string | null {
  for (const rdn of children(name))
    for (const atv of children(rdn))
      if (oidOf(child(atv, 0, "attribute type")) === OID.commonName)
        return stringOf(child(atv, 1, "CN value"));
  return null;
}

/** The certificate the SignerInfo's sid names: issuer and serial, else the first. Its subject's CN. */
function signerName(certificates: readonly Der[], sid: Der): string | null {
  const tbs = (cert: Der): Der[] => children(child(cert, 0, "tbsCertificate"));
  // tbsCertificate: [0] version (optional), serialNumber, signature, issuer, validity, subject.
  const fields = (cert: Der): Der[] => {
    const f = tbs(cert);
    return f[0]?.id === 0xa0 ? f.slice(1) : f;
  };
  const wanted =
    sid.id === 0x30
      ? { issuer: child(sid, 0, "issuer").whole, serial: child(sid, 1, "serial").content }
      : null;
  const match = certificates.find((cert) => {
    const f = fields(cert);
    return (
      wanted !== null &&
      f[0] !== undefined &&
      f[2] !== undefined &&
      sameBytes(f[0].content, wanted.serial) &&
      sameBytes(f[2].whole, wanted.issuer)
    );
  });
  const cert = match ?? certificates[0];
  const subject = cert === undefined ? undefined : fields(cert)[4];
  return subject === undefined ? null : commonName(subject);
}

function attributes(signerInfo: readonly Der[]): Map<string, Der> {
  const out = new Map<string, Der>();
  const signed = signerInfo.find((d) => d.id === 0xa0);
  for (const attr of signed === undefined ? [] : children(signed)) {
    const value = children(child(attr, 1, "attribute values"))[0];
    if (value !== undefined) out.set(oidOf(child(attr, 0, "attribute type")), value);
  }
  return out;
}

function tstInfo(encap: Der): CmsRead["timestamp"] {
  const parts = children(encap);
  if (parts[0] === undefined || oidOf(parts[0]) !== OID.tstInfo || parts[1] === undefined)
    return null;
  const tst = readDer(octets(child(parts[1], 0, "eContent")));
  // TSTInfo: version, policy, messageImprint, serialNumber, genTime,...
  const imprint = child(tst, 2, "messageImprint");
  return {
    digest: algorithm(child(imprint, 0, "hashAlgorithm")),
    imprint: octets(child(imprint, 1, "hashedMessage")),
    genTime: timeOf(child(tst, 4, "genTime")),
  };
}

/** The first SignerInfo of a ContentInfo holding SignedData; null when the bytes are something else. */
export function readCms(contents: Uint8Array): CmsRead | null {
  const info = readDer(contents);
  if (oidOf(child(info, 0, "contentType")) !== OID.signedData) return null;
  const signedData = child(child(info, 1, "[0] content"), 0, "SignedData");
  // SignedData: version, digestAlgorithms, encapContentInfo, [0] certificates, [1] crls, signerInfos.
  const parts = children(signedData);
  const encap = parts[2];
  const certificates = parts.find((d) => d.id === 0xa0);
  const signerInfos = parts.at(-1);
  const signerInfo = signerInfos === undefined ? undefined : children(signerInfos)[0];
  if (encap === undefined || signerInfo === undefined) return null;
  // SignerInfo: version, sid, digestAlgorithm, [0] signedAttrs, signatureAlgorithm, signature, [1] unsignedAttrs.
  const si = children(signerInfo);
  const attrs = attributes(si);
  const time = attrs.get(OID.signingTime);
  return {
    digest: algorithm(child(signerInfo, 2, "digestAlgorithm")),
    messageDigest: attrs.has(OID.messageDigest)
      ? octets(attrs.get(OID.messageDigest) as Der)
      : null,
    signingTime: time === undefined ? null : timeOf(time),
    timestamp: tstInfo(encap),
    signer: signerName(
      certificates === undefined ? [] : children(certificates).filter((c) => c.id === 0x30),
      child(signerInfo, 1, "sid"),
    ),
  };
}
