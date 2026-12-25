// What is read of a PNG's pixels, kept by the picture and not by its bytes in memory: a deck as it was and as it is hold
// the same pictures, and each reading of either inflates them anew.

/** Pictures whose answers are kept, those asked for last. */
const KEPT = 200;

/** What tells a PNG from another without its pixels: its length and the sum that each of its chunks carries; null for
 *  another format, or one whose sums a program left out. */
function nameOf(png: Uint8Array): string | null {
  if (png[0] !== 0x89 || png[1] !== 0x50 || png[2] !== 0x4e || png[3] !== 0x47) return null;
  const view = new DataView(png.buffer, png.byteOffset, png.byteLength);
  const sums: number[] = [];
  for (let at = 8; at + 12 <= png.length;) {
    const end = at + 8 + view.getUint32(at);
    if (end + 4 > png.length) return null;
    sums.push(view.getUint32(end));
    at = end + 4;
  }
  return sums.length === 0 || sums.includes(0) ? null : `${png.length} ${sums.join(" ")}`;
}

/** `read`, done once for each picture. */
export function oncePerPicture<T>(read: (image: Uint8Array) => T): (image: Uint8Array) => T {
  const kept = new Map<string, { readonly answer: T }>();
  return (image) => {
    const name = nameOf(image);
    if (name === null) return read(image);
    const hit = kept.get(name) ?? { answer: read(image) };
    kept.delete(name);
    kept.set(name, hit);
    if (kept.size > KEPT) for (const oldest of kept.keys()) if (kept.size > KEPT) kept.delete(oldest);
    return hit.answer;
  };
}
