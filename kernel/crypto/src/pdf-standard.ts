// PDF's standard security handler at revision 4 (ISO 32000-1 7.6.2 and 7.6.3.3), for the engine's PDF core: the
// file key from an empty user password (algorithm 2), an object's key (algorithm 1, with AES's "sAlT"), and
// AES-128-CBC open and seal of one string or stream body. Bytes only: the caller reads the PDF syntax. No RC4 is
// written.
import { createCipheriv, createDecipheriv, createHash, randomBytes } from "node:crypto";
import { CryptoRefusal } from "./errors.ts";

/** What algorithm 2 reads from the encryption dictionary and the trailer. */
export interface PdfStandardKeyInput {
  /** /O as stored: its first 32 bytes are hashed. */
  readonly owner: Uint8Array;
  /** /P as stored, signed or unsigned. */
  readonly permissions: number;
  /** The first string of the trailer's /ID. */
  readonly id: Uint8Array;
  /** /EncryptMetadata; false adds four 0xFF bytes. */
  readonly encryptMetadata: boolean;
}

const KEY_BYTES = 16;
const BLOCK = 16;
// The padding string of 7.6.3.3, algorithm 2 step a: an empty password is these 32 bytes.
const PADDING = new Uint8Array(
  Buffer.from("28bf4e5e4e758a4164004e56fffa01082e2e00b6d0683e802f0ca9fe6453697a", "hex"),
);
const SALT = Uint8Array.of(0x73, 0x41, 0x6c, 0x54);

const md5 = (...parts: readonly Uint8Array[]): Uint8Array => {
  const hash = createHash("md5");
  for (const part of parts) hash.update(part);
  return new Uint8Array(hash.digest());
};

/** The 16-byte file key of a revision 4 file whose user password is empty. */
export function pdfFileKey(input: PdfStandardKeyInput): Uint8Array {
  if (input.owner.length < 32)
    throw new CryptoRefusal("invalid-input", "/O holds fewer than 32 bytes.");
  const p = input.permissions >>> 0;
  let key = md5(
    PADDING,
    input.owner.subarray(0, 32),
    Uint8Array.of(p & 0xff, (p >>> 8) & 0xff, (p >>> 16) & 0xff, p >>> 24),
    input.id,
    input.encryptMetadata ? new Uint8Array(0) : Uint8Array.of(0xff, 0xff, 0xff, 0xff),
  );
  for (let i = 0; i < 50; i++) key = md5(key.subarray(0, KEY_BYTES));
  return key.subarray(0, KEY_BYTES);
}

/** An object's AES key: the file key, the object's number and generation low byte first, then "sAlT". */
export function pdfObjectKey(fileKey: Uint8Array, num: number, gen: number): Uint8Array {
  if (fileKey.length !== KEY_BYTES)
    throw new CryptoRefusal("invalid-input", "a file key is 16 bytes.");
  const tail = Uint8Array.of(
    num & 0xff,
    (num >>> 8) & 0xff,
    (num >>> 16) & 0xff,
    gen & 0xff,
    (gen >>> 8) & 0xff,
  );
  return md5(fileKey, tail, SALT).subarray(0, KEY_BYTES);
}

/** The plain bytes of IV ‖ ciphertext, or null when the length or the PKCS #7 padding is not valid. */
export function pdfAesOpen(objectKey: Uint8Array, data: Uint8Array): Uint8Array | null {
  if (data.length < 2 * BLOCK || data.length % BLOCK !== 0) return null;
  const decipher = createDecipheriv("aes-128-cbc", objectKey, data.subarray(0, BLOCK));
  decipher.setAutoPadding(false);
  const plain = new Uint8Array(
    Buffer.concat([decipher.update(data.subarray(BLOCK)), decipher.final()]),
  );
  const pad = plain[plain.length - 1] ?? 0;
  if (pad < 1 || pad > BLOCK) return null;
  for (let i = plain.length - pad; i < plain.length; i++) if (plain[i] !== pad) return null;
  return plain.subarray(0, plain.length - pad);
}

/** A random 16-byte IV, then the AES-128-CBC ciphertext of `plain` with PKCS #7 padding. */
export function pdfAesSeal(objectKey: Uint8Array, plain: Uint8Array): Uint8Array {
  const iv = new Uint8Array(randomBytes(BLOCK));
  const cipher = createCipheriv("aes-128-cbc", objectKey, iv);
  return new Uint8Array(Buffer.concat([iv, cipher.update(plain), cipher.final()]));
}
