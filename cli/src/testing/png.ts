// Pictures for the deck folder's tests: a white square of `size` pixels with a black square inside it, from pixel
// `from` to pixel `to` (both included) on each axis, 8-bit RGB; a see-through band with ink at its foot; and a square
// dark left of a column and see-through from it, as an interlaced PNG and as a GIF.
import { deflateSync } from "node:zlib";

const CRC = Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});

function crc32(bytes: Uint8Array): number {
  let c = 0xffffffff;
  for (const b of bytes) c = (CRC[(c ^ b) & 255] ?? 0) ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function chunk(kind: string, data: Uint8Array): Buffer {
  const head = Buffer.alloc(8);
  head.writeUInt32BE(data.length, 0);
  head.write(kind, 4, "latin1");
  const tail = Buffer.alloc(4);
  tail.writeUInt32BE(crc32(Buffer.concat([head.subarray(4), data])), 0);
  return Buffer.concat([head, data, tail]);
}

export function framedSquarePng(size: number, from: number, to: number): Uint8Array {
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0);
  ihdr.writeUInt32BE(size, 4);
  ihdr.set([8, 2, 0, 0, 0], 8);
  const raw = Buffer.alloc(size * (size * 3 + 1), 255);
  for (let y = 0; y < size; y++) {
    raw[y * (size * 3 + 1)] = 0;
    for (let x = from; x <= to && y >= from && y <= to; x++)
      raw.fill(0, y * (size * 3 + 1) + 1 + x * 3, y * (size * 3 + 1) + 4 + x * 3);
  }
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk("IHDR", ihdr),
    chunk("IDAT", deflateSync(raw)),
    chunk("IEND", new Uint8Array(0)),
  ]);
}

/**
 * A see-through image `w` × `h` pixels, dark from row `from` down, and dark from row 0 in the columns from `logo` on:
 * a band at a picture's foot, with a mark at its right that reaches its top. 8-bit RGBA.
 */
export function bandPng(w: number, h: number, from: number, logo: number): Uint8Array {
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0);
  ihdr.writeUInt32BE(h, 4);
  ihdr.set([8, 6, 0, 0, 0], 8);
  const row = w * 4 + 1;
  const raw = Buffer.alloc(h * row, 0);
  for (let y = 0; y < h; y++)
    for (let x = 0; x < w; x++)
      if (y >= from || x >= logo) raw.set([31, 78, 121, 255], y * row + 1 + x * 4);
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk("IHDR", ihdr),
    chunk("IDAT", deflateSync(raw)),
    chunk("IEND", new Uint8Array(0)),
  ]);
}

const range = (from: number, to: number, step: number): number[] =>
  Array.from({ length: Math.max(0, Math.ceil((to - from) / step)) }, (_, k) => from + k * step);

/** A square of `size` pixels, dark left of column `clear` and see-through from it, 8-bit RGBA in Adam7's passes. */
export function interlacedStripPng(size: number, clear: number): Uint8Array {
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0);
  ihdr.writeUInt32BE(size, 4);
  ihdr.set([8, 6, 0, 0, 1], 8);
  const passes = [
    [0, 0, 8, 8],
    [4, 0, 8, 8],
    [0, 4, 4, 8],
    [2, 0, 4, 4],
    [0, 2, 2, 4],
    [1, 0, 2, 2],
    [0, 1, 1, 2],
  ] as const;
  const raw: number[] = [];
  for (const [x0, y0, dx, dy] of passes) {
    const xs = range(x0, size, dx);
    for (const _ of xs.length === 0 ? [] : range(y0, size, dy)) {
      raw.push(0);
      for (const x of xs) raw.push(...(x < clear ? [31, 78, 121, 255] : [255, 255, 255, 0]));
    }
  }
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk("IHDR", ihdr),
    chunk("IDAT", deflateSync(Buffer.from(raw))),
    chunk("IEND", new Uint8Array(0)),
  ]);
}

/**
 * The same square as a GIF of two colours, the second see-through: LZW codes of 3 bits, a clear code before every two
 * pixels, so no code grows. `min`: the LZW code size the file states, 2 for one any reader decodes.
 */
export function stripGif(size: number, clear: number, min = 2): Uint8Array {
  const le = (v: number): number[] => [v & 255, v >> 8];
  const codes: number[] = [];
  for (let i = 0; i < size * size; i += 2) {
    codes.push(4);
    for (const k of [i, i + 1]) if (k < size * size) codes.push(k % size < clear ? 0 : 1);
  }
  codes.push(5);
  const data: number[] = [];
  let [bits, n] = [0, 0];
  for (const c of codes) {
    bits |= c << n;
    n += 3;
    for (; n >= 8; n -= 8, bits >>= 8) data.push(bits & 255);
  }
  if (n > 0) data.push(bits & 255);
  const blocks = range(0, data.length, 255).flatMap((k) => {
    const part = data.slice(k, k + 255);
    return [part.length, ...part];
  });
  return Uint8Array.from([
    ...Buffer.from("GIF89a", "latin1"),
    ...le(size),
    ...le(size),
    0x80,
    0,
    0,
    ...[31, 78, 121, 255, 255, 255],
    ...[0x21, 0xf9, 4, 1, 0, 0, 1, 0],
    ...[0x2c, 0, 0, 0, 0, ...le(size), ...le(size), 0],
    min,
    ...blocks,
    0,
    0x3b,
  ]);
}
