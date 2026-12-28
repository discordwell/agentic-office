// Whether two archive entries hold the same bytes, by the bytes they are packed as, without inflating either.
import type { ZipEntry } from "./zip-read.ts";

export const sameBytes = (x: Uint8Array, y: Uint8Array): boolean => Buffer.compare(x, y) === 0;

/** The bytes an entry is packed as. */
export const packedOf = (e: ZipEntry): Uint8Array => e.record.subarray(e.dataStart, e.dataStart + e.compressedSize);

/** Whether two entries hold the same bytes packed alike, so what one inflates to the other does. */
export function samePacked(a: ZipEntry, b: ZipEntry): boolean {
  return (
    a === b ||
    (a.method === b.method &&
      a.size === b.size &&
      a.crc === b.crc &&
      sameBytes(packedOf(a), packedOf(b)))
  );
}
