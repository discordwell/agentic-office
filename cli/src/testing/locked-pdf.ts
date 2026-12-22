// A made-up PDF locked as a reader's "restrict editing" locks it (ISO 32000-1 7.6, /V 1 /R 2, RC4 with a key of 40
// bits): with no user password everybody opens it, with one a reader asks for it first.
import { createHash } from "node:crypto";
import { pdfBytes } from "./pdf-bytes.ts";

const PAD = Buffer.from("28bf4e5e4e758a4164004e56fffa01082e2e00b6d0683e802f0ca9fe6453697a", "hex");
const ID = Buffer.from("00112233445566778899aabbccddeeff", "hex");
/** /P: printing alone is allowed. */
const PRINT_ONLY = -60;

const md5 = (...parts: readonly Uint8Array[]): Buffer => createHash("md5").update(Buffer.concat(parts)).digest();
const padded = (password: string): Buffer => Buffer.concat([Buffer.from(password, "latin1"), PAD]).subarray(0, 32);

function rc4(key: Uint8Array, data: Uint8Array): Buffer {
  const s = Uint8Array.from({ length: 256 }, (_, i) => i);
  const swap = (a: number, b: number): void => {
    [s[a], s[b]] = [s[b] ?? 0, s[a] ?? 0];
  };
  for (let i = 0, j = 0; i < 256; i++) {
    j = (j + (s[i] ?? 0) + (key[i % key.length] ?? 0)) & 255;
    swap(i, j);
  }
  let [i, j] = [0, 0];
  return Buffer.from(
    data.map((x) => {
      i = (i + 1) & 255;
      j = (j + (s[i] ?? 0)) & 255;
      swap(i, j);
      return x ^ (s[((s[i] ?? 0) + (s[j] ?? 0)) & 255] ?? 0);
    }),
  );
}

/** The file of these objects (pdf-bytes.ts), locked; `user` is what a reader asks for, "" for nothing. */
export function lockedPdf(bodies: readonly string[], user = ""): Uint8Array {
  const owner = rc4(md5(padded("the owner's")).subarray(0, 5), padded(user));
  const permits = Buffer.alloc(4);
  permits.writeInt32LE(PRINT_ONLY);
  const key = md5(padded(user), owner, permits, ID).subarray(0, 5);
  const sealed = bodies.map((body, i) => {
    const own = md5(key, Uint8Array.of((i + 1) & 255, (i + 1) >> 8, 0, 0, 0)).subarray(0, 10);
    const seal = (text: string): Buffer => rc4(own, Buffer.from(text, "latin1"));
    const [, dict = body, data = null] = /^([\s\S]*?\nstream\n)([\s\S]*)\nendstream$/u.exec(body) ?? [];
    const strings = dict.replace(/\(([^()\\]*)\)/gu, (_, text: string) => `<${seal(text).toString("hex")}>`);
    return data === null ? strings : `${strings}${seal(data).toString("latin1")}\nendstream`;
  });
  const lock = `<< /Filter /Standard /V 1 /R 2 /P ${PRINT_ONLY} /O <${owner.toString("hex")}> /U <${rc4(key, PAD).toString("hex")}> >>`;
  const file = Buffer.from(pdfBytes([...sealed, lock])).toString("latin1");
  const id = `<${ID.toString("hex")}>`;
  return Uint8Array.from(Buffer.from(file.replace("/Root 1 0 R >>", `/Root 1 0 R /Encrypt ${bodies.length + 1} 0 R /ID [${id} ${id}] >>`), "latin1"));
}
