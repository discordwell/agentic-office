// CRC-32 as ZIP uses it (IEEE 802.3, reflected, polynomial 0xEDB88320).
import { crc32 as sum } from "node:zlib";
import type { WorkMeter } from "../xml/meter.ts";

export function crc32(bytes: Uint8Array, meter?: WorkMeter): number {
  if (meter !== undefined) meter.units += bytes.length;
  return sum(bytes);
}

/** A row of bits times a matrix over GF(2), whose rows are 32 numbers. */
function times(matrix: Uint32Array, bits: number): number {
  let out = 0;
  for (let k = 0, left = bits >>> 0; left !== 0; k++, left >>>= 1) if ((left & 1) !== 0) out ^= matrix[k] ?? 0;
  return out >>> 0;
}
const squared = (m: Uint32Array): Uint32Array => m.map((row) => times(m, row));

/** What 2^k zero bytes behind some bytes make of their sum, by k. */
const ZEROS: Uint32Array[] = [];
function zeros(k: number): Uint32Array {
  if (ZEROS.length === 0) {
    const bit = Uint32Array.from({ length: 32 }, (_, n) => (n === 0 ? 0xedb88320 : 2 ** (n - 1)));
    ZEROS.push(squared(squared(squared(bit))));
  }
  for (let n = ZEROS.length; n <= k; n++) ZEROS.push(squared(ZEROS[n - 1] as Uint32Array));
  return ZEROS[k] as Uint32Array;
}

/** The sum of some bytes with `length` more behind them, from the sum of either. */
export function crcOfBoth(first: number, second: number, length: number): number {
  let out = first;
  for (let k = 0, left = length; left > 0; k++, left = Math.floor(left / 2)) if (left % 2 === 1) out = times(zeros(k), out);
  return (out ^ second) >>> 0;
}
