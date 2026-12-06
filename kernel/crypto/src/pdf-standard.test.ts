// PDF's standard security handler at revision 4 against qpdf 12.3.2's own reading of two files it encrypted with an
// empty user password, `--bits=128 --use-aes=y`, one of them `--cleartext-metadata`: the file key that its
// `--show-encryption-key` printed, and strings of those files with the plain text their source held.
import { createCipheriv } from "node:crypto";
import { describe, expect, test } from "vitest";
import { pdfAesOpen, pdfAesSeal, pdfFileKey, pdfObjectKey } from "./pdf-standard.ts";

const hex = (text: string): Uint8Array => new Uint8Array(Buffer.from(text, "hex"));
const text = (bytes: Uint8Array | null): string | null =>
  bytes === null ? null : Buffer.from(bytes).toString("latin1");

// qpdf's encryption dictionary and trailer /ID; P -4 is every permission.
const QPDF = {
  owner: hex("9471d3661d97acd9434de7fcd6d6dcfe8b51b0bf2ba71d7a97a155b7f37affb5"),
  permissions: -4,
  id: hex("0123456789abcdef0123456789abcdef"),
};

describe("the file key from an empty user password", () => {
  test.each([
    ["the metadata encrypted", true, "13c3f2e7a1ff4e96816b69c31dba49e5"],
    ["/EncryptMetadata false", false, "1df9c2a00c7b4ed7d5147f1081a99837"],
  ])("is qpdf's with %s", (_, encryptMetadata, key) => {
    expect(Buffer.from(pdfFileKey({ ...QPDF, encryptMetadata })).toString("hex")).toBe(key);
  });

  test("reads /P stored unsigned as the same 32 bits", () => {
    const signed = pdfFileKey({ ...QPDF, encryptMetadata: true });
    const unsigned = pdfFileKey({ ...QPDF, permissions: 2 ** 32 - 4, encryptMetadata: true });
    expect(unsigned).toEqual(signed);
  });
});

describe("a string qpdf encrypted", () => {
  test.each([
    [
      "the Info's /Title, object 2",
      2,
      "13c3f2e7a1ff4e96816b69c31dba49e5",
      "201d441e43667afd90767e5d3fd7bdcc4329aa91d886ea6ed171cbe1e7ca7d30",
      "PD24 vector",
    ],
    [
      "the Info's /Producer, object 2",
      2,
      "13c3f2e7a1ff4e96816b69c31dba49e5",
      "179a9f3863efde5a90f573971c56739a5686c42b1a4bd58410d3579afba5ac65",
      "hand",
    ],
    [
      "a widget's /T, object 8",
      8,
      "13c3f2e7a1ff4e96816b69c31dba49e5",
      "798f38d51192135038c6225ffcf5c9c7240c0774f0fe510d71c7d08e88d72d4c",
      "Name",
    ],
    [
      "the /Title under /EncryptMetadata false",
      2,
      "1df9c2a00c7b4ed7d5147f1081a99837",
      "f90e11f3b191c6f8202dff378e2a26a4bbbdf94b1375ac4604f595f74f626238",
      "PD24 vector",
    ],
  ])("opens to its source's text: %s", (_, num, fileKey, stored, plain) => {
    expect(text(pdfAesOpen(pdfObjectKey(hex(fileKey), num, 0), hex(stored)))).toBe(plain);
  });

  test("does not open under another object's key", () => {
    const otherKey = pdfObjectKey(hex("13c3f2e7a1ff4e96816b69c31dba49e5"), 2, 0);
    const stored = hex("798f38d51192135038c6225ffcf5c9c7240c0774f0fe510d71c7d08e88d72d4c");
    expect(text(pdfAesOpen(otherKey, stored))).not.toBe("Name");
  });
});

describe("open refuses what is not IV, ciphertext and PKCS #7 padding", () => {
  const key = hex("000102030405060708090a0b0c0d0e0f");
  /** Two blocks ending in `last`, encrypted with no padding added. */
  const unpadded = (last: number): Uint8Array => {
    const iv = new Uint8Array(16);
    const cipher = createCipheriv("aes-128-cbc", key, iv).setAutoPadding(false);
    const block = new Uint8Array(16).fill(7);
    block[15] = last;
    return new Uint8Array(Buffer.concat([iv, cipher.update(block), cipher.final()]));
  };
  test.each([
    ["a last byte of 0", unpadded(0)],
    ["a last byte past 16", unpadded(17)],
    ["a pad of 2 over a byte that is not 2", unpadded(2)],
    ["an IV alone", new Uint8Array(16)],
    ["a length that is not whole blocks", new Uint8Array(40)],
  ])("%s", (_, data) => {
    expect(pdfAesOpen(key, data)).toBeNull();
  });
  test("but opens a block padded to its end", () => {
    expect(pdfAesOpen(key, unpadded(1))).toEqual(new Uint8Array(15).fill(7));
  });
});

describe("seal", () => {
  const key = pdfObjectKey(hex("13c3f2e7a1ff4e96816b69c31dba49e5"), 12, 0);
  test.each([0, 1, 15, 16, 17, 1000])("opens again to %i bytes, behind a fresh IV", (n) => {
    const plain = Uint8Array.from({ length: n }, (_, i) => (i * 31) & 0xff);
    const [a, b] = [pdfAesSeal(key, plain), pdfAesSeal(key, plain)];
    expect({
      opened: pdfAesOpen(key, a),
      length: a.length,
      sameIv: Buffer.compare(a.subarray(0, 16), b.subarray(0, 16)) === 0,
    }).toEqual({ opened: plain, length: 16 + 16 * (Math.floor(n / 16) + 1), sameIv: false });
  });
});
