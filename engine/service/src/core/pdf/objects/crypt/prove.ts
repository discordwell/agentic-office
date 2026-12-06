// Whether the file accepts the key derived from the empty user password. The standard's own test of a user password
// (ISO 32000-1 7.6.3.4, algorithm 6) needs RC4, which this build does not write, so the file's bodies decide.
import { inflateSync } from "fflate";
import type { Opened } from "./bodies.ts";

const FIRST_BODIES = 16;
const FLATE_TRIES = 16;

const adler32 = (data: Uint8Array): number => {
  let a = 1;
  let b = 0;
  for (const x of data) {
    a = (a + x) % 65_521;
    b = (b + a) % 65_521;
  }
  return ((b << 16) | a) >>> 0;
};

/** A zlib stream that inflates to its final block and ends in its data's Adler-32, trailing end-of-line bytes aside. */
function inflatesWhole(data: Uint8Array): boolean {
  let end = data.length;
  while (end > 6 && (data[end - 1] === 0x0a || data[end - 1] === 0x0d)) end--;
  const [cmf = 0, flg = 0] = data;
  if ((cmf & 0x0f) !== 8 || (cmf * 256 + flg) % 31 !== 0 || end < 6) return false;
  try {
    const out = inflateSync(data.subarray(2, end - 4));
    const stored = data.subarray(end - 4, end);
    const want =
      ((stored[0] ?? 0) * 2 ** 24 +
        ((stored[1] ?? 0) << 16) +
        ((stored[2] ?? 0) << 8) +
        (stored[3] ?? 0)) >>>
      0;
    return adler32(out) === want;
  } catch {
    return false;
  }
}

/**
 * The rule: in object-number order, each of the first 16 encrypted bodies must end in valid PKCS #7 padding, and one
 * of the first 16 FlateDecode streams must inflate to its end with a correct Adler-32. Under a wrong key a body's
 * padding is valid by chance about once in 255 and a checksum once in 2^32, so a file with a user password fails
 * both. A file with no encrypted body needs no key. One with no FlateDecode stream rests on its padding alone.
 */
export function provesKey(opened: readonly Opened[]): boolean {
  if (!opened.slice(0, FIRST_BODIES).every((o) => o.ok)) return false;
  const flate = opened
    .filter((o) => o.kind === "stream" && o.filter === "FlateDecode")
    .slice(0, FLATE_TRIES);
  return flate.length === 0 || flate.some((o) => o.ok && inflatesWhole(o.data));
}
