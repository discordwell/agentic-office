// A TIFF's directories (TIFF 6.0): the byte order, then each directory's entries by tag. A TIFF file's pages and a
// JPEG's EXIF are both read by it.
import { Unread, type Orientation } from "./types.ts";

/** Bytes a value of each field type takes, by the type's number. */
const SIZES = [0, 1, 1, 2, 4, 8, 1, 1, 2, 4, 8, 4, 8] as const;

export interface Ifd {
  /** A tag's numbers; none where the directory lacks it. */
  numbers(tag: number): readonly number[];
  number(tag: number, otherwise: number): number;
  /** A tag's bytes as stored. */
  bytes(tag: number): Uint8Array | null;
  readonly next: number;
}

export interface TiffHead {
  readonly first: number;
  read(at: number): Ifd;
}

/** The header of `b`, or null when it is no TIFF. */
export function tiffHead(b: Uint8Array): TiffHead | null {
  const order = String.fromCharCode(b[0] ?? 0, b[1] ?? 0);
  if (b.length < 8 || (order !== "II" && order !== "MM")) return null;
  const little = order === "II";
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  if (v.getUint16(2, little) !== 42) return null;
  return { first: v.getUint32(4, little), read: (at) => ifdAt(b, v, little, at) };
}

interface Entry {
  readonly type: number;
  readonly count: number;
  readonly at: number;
}

function ifdAt(b: Uint8Array, v: DataView, little: boolean, at: number): Ifd {
  const inside = (from: number, n: number): void => {
    if (from < 0 || from + n > b.length) throw new Unread("is cut short: it ends before its data does");
  };
  inside(at, 2);
  const count = v.getUint16(at, little);
  inside(at + 2, count * 12);
  const entries = new Map<number, Entry>();
  for (let i = 0; i < count; i++) {
    const e = at + 2 + i * 12;
    const type = v.getUint16(e + 2, little);
    const n = v.getUint32(e + 4, little);
    const size = (SIZES[type] ?? 0) * n;
    entries.set(v.getUint16(e, little), {
      type,
      count: n,
      at: size <= 4 ? e + 8 : v.getUint32(e + 8, little),
    });
  }
  const one = (e: Entry, i: number): number => {
    const p = e.at + i * (SIZES[e.type] ?? 0);
    if (e.type === 3) return v.getUint16(p, little);
    if (e.type === 4) return v.getUint32(p, little);
    if (e.type === 5) return v.getUint32(p, little) / Math.max(1, v.getUint32(p + 4, little));
    return b[p] ?? 0;
  };
  const numbers = (tag: number): number[] => {
    const e = entries.get(tag);
    if (e === undefined) return [];
    inside(e.at, (SIZES[e.type] ?? 0) * e.count);
    return Array.from({ length: e.count }, (_, i) => one(e, i));
  };
  const after = at + 2 + count * 12;
  return {
    numbers,
    number: (tag, otherwise) => numbers(tag)[0] ?? otherwise,
    bytes(tag) {
      const e = entries.get(tag);
      if (e === undefined) return null;
      const n = (SIZES[e.type] ?? 0) * e.count;
      inside(e.at, n);
      return b.subarray(e.at, e.at + n);
    },
    next: after + 4 <= b.length ? v.getUint32(after, little) : 0,
  };
}

const ORIENTATION = 0x0112;

export function orientationOf(ifd: Ifd): Orientation {
  const o = ifd.number(ORIENTATION, 1);
  return o >= 1 && o <= 8 ? (o as Orientation) : 1;
}
