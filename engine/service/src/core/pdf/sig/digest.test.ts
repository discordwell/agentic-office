import { createHash } from "node:crypto";
import { describe, expect, test } from "vitest";
import { readCms } from "./cms.ts";
import { checkDigest } from "./digest.ts";
import { detachedCms, SHA1, SHA256 } from "./testing/cms.ts";

const FILE = Uint8Array.from({ length: 400 }, (_, i) => (i * 7) & 0xff);
const RANGE = [0, 100, 300, 100] as const;
const signed = (): Uint8Array =>
  new Uint8Array([...FILE.subarray(0, 100), ...FILE.subarray(300, 400)]);
const sha = (alg: string, b: Uint8Array): Uint8Array =>
  new Uint8Array(createHash(alg).update(b).digest());

describe("the digest check", () => {
  test("a CMS signature is intact when the range digests to its signed messageDigest", () => {
    const cms = detachedCms({ digestOid: SHA256, messageDigest: sha("sha256", signed()) });
    expect(checkDigest(FILE, RANGE, "adbe.pkcs7.detached", cms).verdict).toBe("intact");
    expect(checkDigest(FILE, RANGE, "ETSI.CAdES.detached", cms).verdict).toBe("intact");
  });

  test("one byte changed inside the range breaks it", () => {
    const cms = detachedCms({ digestOid: SHA256, messageDigest: sha("sha256", signed()) });
    const changed = FILE.slice();
    changed[50] = (changed[50] ?? 0) ^ 1;
    expect(checkDigest(changed, RANGE, "adbe.pkcs7.detached", cms).verdict).toBe("broken");
  });

  test("a byte outside the range, where /Contents sits, changes nothing", () => {
    const cms = detachedCms({ digestOid: SHA256, messageDigest: sha("sha256", signed()) });
    const changed = FILE.slice();
    changed[200] = (changed[200] ?? 0) ^ 1;
    expect(checkDigest(changed, RANGE, "adbe.pkcs7.detached", cms).verdict).toBe("intact");
  });

  test("an RFC 3161 timestamp is judged by its messageImprint, not its messageDigest", () => {
    const cms = detachedCms({
      digestOid: SHA256,
      messageDigest: sha("sha256", new Uint8Array([1, 2, 3])),
      tst: { imprintOid: SHA256, imprint: sha("sha256", signed()) },
    });
    expect(checkDigest(FILE, RANGE, "ETSI.RFC3161", cms).verdict).toBe("intact");
    const wrongImprint = detachedCms({
      digestOid: SHA256,
      messageDigest: sha("sha256", signed()),
      tst: { imprintOid: SHA256, imprint: sha("sha256", new Uint8Array([9])) },
    });
    expect(checkDigest(FILE, RANGE, "ETSI.RFC3161", wrongImprint).verdict).toBe("broken");
  });

  test("an algorithm kernel/crypto does not digest is not_checked, and says which", () => {
    const cms = detachedCms({ digestOid: SHA1, messageDigest: sha("sha1", signed()) });
    const read = checkDigest(FILE, RANGE, "adbe.pkcs7.detached", cms);
    expect(read.verdict).toBe("not_checked");
    expect(read.detail).toContain(SHA1);
  });

  test("a signature with no CMS, and contents that are no CMS, are not_checked", () => {
    expect(checkDigest(FILE, RANGE, "adbe.x509.rsa_sha1", new Uint8Array(8)).verdict).toBe(
      "not_checked",
    );
    expect(
      checkDigest(
        FILE,
        RANGE,
        "adbe.pkcs7.detached",
        new Uint8Array([0x30, 0x03, 0x02, 0x01, 0x01]),
      ).verdict,
    ).toBe("not_checked");
  });

  test("a range that runs past the file is broken", () => {
    const cms = detachedCms({ digestOid: SHA256, messageDigest: sha("sha256", signed()) });
    expect(checkDigest(FILE, [0, 100, 300, 200], "adbe.pkcs7.detached", cms).verdict).toBe(
      "broken",
    );
  });

  test("the signer's name is its certificate's common name, and zero padding after the CMS is ignored", () => {
    const cms = detachedCms({
      digestOid: SHA256,
      messageDigest: sha("sha256", signed()),
      signer: "Marlow County Clerk",
    });
    const padded = new Uint8Array([...cms, ...new Uint8Array(64)]);
    expect(readCms(padded)?.signer).toBe("Marlow County Clerk");
  });
});
