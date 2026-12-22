// Whether a part, or an archive entry, holds the same bytes in two documents, without inflating what was copied.
import type { OpenDocument } from "@agentic-office/contracts";
import { partBytes, slotOf } from "./package.ts";
import type { ZipEntry } from "./zip-read.ts";

const sameBytes = (x: Uint8Array, y: Uint8Array): boolean => {
  if (x.length !== y.length) return false;
  for (let k = 0; k < x.length; k++) if (x[k] !== y[k]) return false;
  return true;
};

/** Whether two entries hold the same bytes packed alike, so what one inflates to the other does. */
export function samePacked(a: ZipEntry, b: ZipEntry): boolean {
  const packed = (e: ZipEntry): Uint8Array =>
    e.record.subarray(e.dataStart, e.dataStart + e.compressedSize);
  return (
    a === b ||
    (a.method === b.method &&
      a.size === b.size &&
      a.crc === b.crc &&
      sameBytes(packed(a), packed(b)))
  );
}

/**
 * Whether the part holds the same bytes, uncompressed, in both documents: false when either lacks it or cannot be
 * read. A part neither edited shares its slot or its archive entry, and an entry copied into a saved package keeps its
 * compressed bytes, which inflate the same: those compare without inflating, as a write's checks compare every part.
 */
export function samePart(a: OpenDocument, b: OpenDocument, name: string): boolean {
  const [x, y] = [slotOf(a, name), slotOf(b, name)];
  if (x === undefined || y === undefined) return false;
  if (x.part === y.part || (x.data !== null && x.data === y.data)) return true;
  if (x.data === null && y.data === null && x.entry !== null && y.entry !== null)
    if (samePacked(x.entry, y.entry)) return true;
  const [bx, by] = [partBytes(a, name), partBytes(b, name)];
  return bx !== undefined && by !== undefined && bx.ok && by.ok && sameBytes(bx.bytes, by.bytes);
}
