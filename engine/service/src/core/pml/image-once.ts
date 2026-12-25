// What is read of a picture's pixels, kept by the picture and not by its bytes in memory: a deck as it was and as it is
// hold the same pictures, and each reading of either inflates them anew.
import { crc32 } from "../opc/index.ts";

/** Pictures whose answers are kept, those asked for last. */
const KEPT = 200;

/** The sum that each chunk of a PNG carries; null for another format, or one that a program cut short or wrote no sums in. */
function sumsIn(image: Uint8Array): readonly number[] | null {
  if (image[0] !== 0x89 || image[1] !== 0x50 || image[2] !== 0x4e || image[3] !== 0x47) return null;
  const view = new DataView(image.buffer, image.byteOffset, image.byteLength);
  const sums: number[] = [];
  for (let at = 8; at + 12 <= image.length;) {
    const end = at + 8 + view.getUint32(at);
    if (end + 4 > image.length) return null;
    sums.push(view.getUint32(end));
    at = end + 4;
  }
  return sums.length === 0 || sums.includes(0) ? null : sums;
}

/** What tells a picture from another. */
const nameOf = (image: Uint8Array): string => `${image.length} ${(sumsIn(image) ?? [crc32(image)]).join(" ")}`;

/** `read`, done once for each picture. */
export function oncePerPicture<T>(read: (image: Uint8Array) => T): (image: Uint8Array) => T {
  const kept = new Map<string, { readonly answer: T }>();
  return (image) => {
    const name = nameOf(image);
    const hit = kept.get(name) ?? { answer: read(image) };
    kept.delete(name);
    kept.set(name, hit);
    if (kept.size > KEPT) for (const oldest of kept.keys()) if (kept.size > KEPT) kept.delete(oldest);
    return hit.answer;
  };
}
