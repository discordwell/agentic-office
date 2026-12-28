// A GIF's first frame as raster.ts gives an image: 8-bit palette indices, the frame's see-through colour at alpha 0,
// and outside the frame that colour, else the background's. Null for bytes that are no GIF or do not decode.
import type { Image } from "./raster.ts";

/** The data of the sub-blocks from `at` joined, and where they end; null when they run past the bytes. */
function subBlocks(b: Uint8Array, at: number): { data: Uint8Array; end: number } | null {
  const parts: Uint8Array[] = [];
  let k = at;
  for (;;) {
    const n = b[k];
    if (n === undefined) return null;
    if (n === 0) break;
    if (k + 1 + n > b.length) return null;
    parts.push(b.subarray(k + 1, k + 1 + n));
    k += 1 + n;
  }
  return { data: Buffer.concat(parts), end: k + 1 };
}

/** `count` indices from LZW data of `min` bits a colour; null when the data is not LZW. */
function lzw(data: Uint8Array, min: number, count: number): Uint8Array | null {
  if (min < 2 || min > 8) return null;
  const clear = 1 << min;
  const end = clear + 1;
  const prefix = new Int32Array(4096).fill(-1);
  const suffix = new Uint8Array(4096);
  const first = new Uint8Array(4096);
  const length = new Int32Array(4096);
  for (let i = 0; i < clear; i++) [suffix[i], first[i], length[i]] = [i, i, 1];
  const out = new Uint8Array(count);
  let [n, size, next, prev, acc, bits, at] = [0, min + 1, end + 1, -1, 0, 0, 0];
  const emit = (code: number): void => {
    const len = length[code] ?? 1;
    let c = code;
    for (let k = len - 1; k >= 0 && c >= 0; k--) {
      if (n + k < count) out[n + k] = suffix[c] ?? 0;
      c = prefix[c] ?? -1;
    }
    n += len;
  };
  while (n < count) {
    while (bits < size) {
      // A stream that ends early leaves the rest of the frame at index 0, as viewers draw it.
      if (at >= data.length) return n === 0 ? null : out;
      acc |= (data[at++] ?? 0) << bits;
      bits += 8;
    }
    const code = acc & ((1 << size) - 1);
    acc >>>= size;
    bits -= size;
    if (code === clear) {
      [size, next, prev] = [min + 1, end + 1, -1];
      continue;
    }
    if (code === end) break;
    if (code > next || (prev < 0 && code >= clear)) return null;
    if (prev >= 0 && next < 4096) {
      prefix[next] = prev;
      suffix[next] = code === next ? (first[prev] ?? 0) : (first[code] ?? 0);
      first[next] = first[prev] ?? 0;
      length[next] = (length[prev] ?? 0) + 1;
      next++;
      if (next === 1 << size && size < 12) size++;
    }
    emit(code);
    prev = code;
  }
  return out;
}

/** The order an interlaced frame's rows come in: every 8th from 0, every 8th from 4, every 4th from 2, the odd ones. */
const interlaced = (h: number): number[] =>
  [
    [0, 8],
    [4, 8],
    [2, 4],
    [1, 2],
  ].flatMap(([from = 0, step = 1]) =>
    Array.from({ length: Math.max(0, Math.ceil((h - from) / step)) }, (_, k) => from + k * step),
  );

export function gifImage(b: Uint8Array, most: number): Image | null {
  const head = String.fromCharCode(...b.subarray(0, 6));
  if (head !== "GIF87a" && head !== "GIF89a") return null;
  const u16 = (k: number): number => (b[k] ?? 0) | ((b[k + 1] ?? 0) << 8);
  const [w, h, flags, bg] = [u16(6), u16(8), b[10] ?? 0, b[11] ?? 0];
  if (w === 0 || h === 0 || w * h > most) return null;
  let at = 13;
  let palette = new Uint8Array(0);
  if ((flags & 0x80) !== 0) {
    palette = b.slice(at, at + (3 << ((flags & 7) + 1)));
    at += palette.length;
  }
  let see = -1;
  while (at < b.length) {
    if (b[at] === 0x21) {
      // A graphic control extension's first flag says its colour index is see-through.
      if (b[at + 1] === 0xf9 && b[at + 2] === 4 && ((b[at + 3] ?? 0) & 1) === 1)
        see = b[at + 6] ?? -1;
      const skipped = subBlocks(b, at + 2);
      if (skipped === null) return null;
      at = skipped.end;
      continue;
    }
    if (b[at] !== 0x2c) return null;
    const [fx, fy, fw, fh, ff] = [
      u16(at + 1),
      u16(at + 3),
      u16(at + 5),
      u16(at + 7),
      b[at + 9] ?? 0,
    ];
    at += 10;
    if ((ff & 0x80) !== 0) {
      palette = b.slice(at, at + (3 << ((ff & 7) + 1)));
      at += palette.length;
    }
    const data = subBlocks(b, at + 1);
    const indices = data === null ? null : lzw(data.data, b[at] ?? 0, fw * fh);
    if (indices === null) return null;
    const rows = Array.from({ length: h }, () => new Uint8Array(w).fill(see >= 0 ? see : bg));
    const order = (ff & 0x40) !== 0 ? interlaced(fh) : Array.from({ length: fh }, (_, k) => k);
    order.forEach((y, k) => {
      const row = rows[fy + y];
      if (row !== undefined && fx < w)
        row.set(indices.subarray(k * fw, k * fw + Math.min(fw, w - fx)), fx);
    });
    const alphas = new Uint8Array(256).fill(255);
    if (see >= 0) alphas[see] = 0;
    return { w, h, depth: 8, type: 3, palette, alphas, icc: null, rows };
  }
  return null;
}
