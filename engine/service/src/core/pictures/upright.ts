// A photo as a person sees it. A phone stores a photo as its sensor lay and says in the file's EXIF how it was held;
// Word, PowerPoint, Excel and LibreOffice draw the stored pixels as they are, so such a photo lies on its side in a
// document. Its pixels are turned for the document, on the blocks and tables the file has, so that they stay what they
// were, and what the EXIF holds beside, where and when the photo was taken, stays out. The person's file is untouched.
import { heldAs, uprightKept } from "../pdf/pictures/jpeg.ts";
import type { Orientation } from "../pdf/pictures/types.ts";
import { samplesOf, type Plane } from "./jpeg-read.ts";
import { jpegOf } from "./jpeg-write.ts";

/** The stored sample at (x, y) of the upright picture, by how it was held (EXIF 2.32, 4.6.4 A, tag 274); w and h stored. */
const STORED: Readonly<Record<Orientation, (x: number, y: number, w: number, h: number) => readonly [number, number]>> = {
  1: (x, y) => [x, y],
  2: (x, y, w) => [w - 1 - x, y],
  3: (x, y, w, h) => [w - 1 - x, h - 1 - y],
  4: (x, y, _, h) => [x, h - 1 - y],
  5: (x, y) => [y, x],
  6: (x, y, _, h) => [y, h - 1 - x],
  7: (x, y, w, h) => [w - 1 - y, h - 1 - x],
  8: (x, y, w) => [w - 1 - y, x],
};

function turned(p: Plane, held: Orientation): Plane {
  const across = held >= 5;
  const [w, rows] = across ? [p.rows, p.w] : [p.w, p.rows];
  // Where a step across the upright picture goes in the stored one, and a step down.
  const at = (x: number, y: number): number => {
    const [sx, sy] = STORED[held](x, y, p.w, p.rows);
    return sy * p.w + sx;
  };
  const [start, right, down] = [at(0, 0), at(1, 0) - at(0, 0), at(0, 1) - at(0, 0)];
  const samples = new Int16Array(w * rows);
  for (let y = 0; y < rows; y++) for (let x = 0; x < w; x++) samples[y * w + x] = p.samples[start + y * down + x * right] ?? 0;
  const quant = across ? p.quant.map((_, i) => p.quant[(i & 7) * 8 + (i >> 3)] ?? 1) : p.quant;
  return { ...p, w, rows, h: across ? p.v : p.h, v: across ? p.h : p.v, quant, samples };
}

const done = new WeakMap<Uint8Array, Uint8Array>();

function made(b: Uint8Array): Uint8Array {
  try {
    const held = heldAs(b);
    if (held === 1) return b;
    const read = samplesOf(b);
    const planes = read.planes.map((p) => turned(p, held));
    const [w, h] = held >= 5 ? [read.h, read.w] : [read.w, read.h];
    return jpegOf({ w, h, planes }, uprightKept(b));
  } catch {
    // A file no part of this reads goes in as it is, as any other picture does.
    return b;
  }
}

/** A picture file's bytes for a document: a JPEG held otherwise than upright with its pixels turned, any other as it is. */
export function uprightPicture(b: Uint8Array): Uint8Array {
  if (b[0] !== 0xff || b[1] !== 0xd8) return b;
  const had = done.get(b) ?? made(b);
  done.set(b, had);
  return had;
}
