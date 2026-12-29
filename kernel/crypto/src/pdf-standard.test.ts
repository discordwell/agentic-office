// The lock of a PDF at revision 4 with an empty password, against what qpdf 12.3.2 gives for two files it locked: the
// key its --show-encryption-key printed, and a text of each file beside the one its source held.
import { createCipheriv } from "node:crypto";
import { expect, test } from "vitest";
import { pdfAesOpen, pdfAesSeal, pdfFileKey, pdfObjectKey } from "./pdf-standard.ts";

const hex = (text: string): Uint8Array => new Uint8Array(Buffer.from(text, "hex"));
const FILE = { owner: hex("9471d3661d97acd9434de7fcd6d6dcfe8b51b0bf2ba71d7a97a155b7f37affb5"), permissions: -4, id: hex("0123456789abcdef0123456789abcdef") };

test("the file's key and each object's open what another program locked, and no other object's key does", () => {
  for (const [encryptMetadata, key, num, stored, plain] of [
    [true, "13c3f2e7a1ff4e96816b69c31dba49e5", 8, "798f38d51192135038c6225ffcf5c9c7240c0774f0fe510d71c7d08e88d72d4c", "Name"],
    [false, "1df9c2a00c7b4ed7d5147f1081a99837", 2, "f90e11f3b191c6f8202dff378e2a26a4bbbdf94b1375ac4604f595f74f626238", "PD24 vector"],
  ] as const) {
    const fileKey = pdfFileKey({ ...FILE, encryptMetadata });
    expect(Buffer.from(fileKey).toString("hex")).toBe(key);
    expect(pdfFileKey({ ...FILE, permissions: 2 ** 32 - 4, encryptMetadata })).toEqual(fileKey);
    expect(Buffer.from(pdfAesOpen(pdfObjectKey(fileKey, num, 0), hex(stored)) ?? []).toString("latin1")).toBe(plain);
    expect(Buffer.from(pdfAesOpen(pdfObjectKey(fileKey, 3, 0), hex(stored)) ?? []).toString("latin1")).not.toBe(plain);
  }
});

test("what is locked opens again whatever its length, each time under another start, and damaged data does not open", () => {
  const key = pdfObjectKey(hex("13c3f2e7a1ff4e96816b69c31dba49e5"), 12, 0);
  for (const n of [0, 1, 15, 16, 1000]) {
    const plain = Uint8Array.from({ length: n }, (_, i) => (i * 31) & 0xff);
    const [a, b] = [pdfAesSeal(key, plain), pdfAesSeal(key, plain)];
    expect([pdfAesOpen(key, a), Buffer.compare(a.subarray(0, 16), b.subarray(0, 16)) === 0]).toEqual([plain, false]);
  }
  /** One block that ends in `last`, with no padding put after it. */
  const ending = (last: number): Uint8Array => {
    const cipher = createCipheriv("aes-128-cbc", key, new Uint8Array(16)).setAutoPadding(false);
    return new Uint8Array(Buffer.concat([new Uint8Array(16), cipher.update(new Uint8Array(16).fill(7).fill(last, 15)), cipher.final()]));
  };
  for (const data of [ending(0), ending(17), ending(2), new Uint8Array(16), new Uint8Array(40)]) expect(pdfAesOpen(key, data)).toBeNull();
  expect(pdfAesOpen(key, ending(1))).toEqual(new Uint8Array(15).fill(7));
});
