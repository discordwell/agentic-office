// An image's pixels as ink.ts reads them: rows of samples packed as a PNG row holds them, its filter undone. A PNG,
// interlaced or not, or a GIF's first frame (gif.ts) as a palette image whose see-through colour has alpha 0. Any
// other image, one that does not decode and one of more than 25 million pixels give null.
import { inflateSync } from "node:zlib";
import { gifImage } from "./gif.ts";

export interface Image {
  readonly w: number;
  readonly h: number;
  /** Bits a sample. */
  readonly depth: number;
  /** PNG's colour type: 0 grey, 2 RGB, 3 palette, 4 grey and alpha, 6 RGBA. */
  readonly type: number;
  readonly palette: Uint8Array;
  /** Alpha by palette index; 255 past its end. */
  readonly alphas: Uint8Array;
  /** The iCCP chunk's data, or null. */
  readonly icc: Uint8Array | null;
  readonly rows: readonly Uint8Array[];
}

export const CHANNELS: Readonly<Record<number, number>> = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 };
const MOST_PIXELS = 25_000_000;
const SIGNATURE = [137, 80, 78, 71, 13, 10, 26, 10];
/** Adam7's passes: first column and row, then the step across and down. */
const PASSES: readonly (readonly [number, number, number, number])[] = [
  [0, 0, 8, 8],
  [4, 0, 8, 8],
  [0, 4, 4, 8],
  [2, 0, 4, 4],
  [0, 2, 2, 4],
  [1, 0, 2, 2],
  [0, 1, 1, 2],
];

export const imageOf = (bytes: Uint8Array): Image | null =>
  pngImage(bytes) ?? gifImage(bytes, MOST_PIXELS);

const paeth = (a: number, b: number, c: number): number => {
  const p = a + b - c;
  const pa = Math.abs(p - a);
  const pb = Math.abs(p - b);
  const pc = Math.abs(p - c);
  return pa <= pb && pa <= pc ? a : pb <= pc ? b : c;
};

/** A PNG's filters by their number, each undone in a row given the row above: a loop of its own each, as a picture has millions of bytes. */
const FILTERS: readonly ((row: Uint8Array, above: Uint8Array, bpp: number) => void)[] = [
  () => undefined,
  (row, _, bpp) => {
    for (let i = bpp; i < row.length; i++) row[i] = (row[i] ?? 0) + (row[i - bpp] ?? 0);
  },
  (row, above) => {
    for (let i = 0; i < row.length; i++) row[i] = (row[i] ?? 0) + (above[i] ?? 0);
  },
  (row, above, bpp) => {
    for (let i = 0; i < row.length; i++) row[i] = (row[i] ?? 0) + (((i < bpp ? 0 : (row[i - bpp] ?? 0)) + (above[i] ?? 0)) >> 1);
  },
  (row, above, bpp) => {
    for (let i = 0; i < row.length; i++) row[i] = (row[i] ?? 0) + (i < bpp ? (above[i] ?? 0) : paeth(row[i - bpp] ?? 0, above[i] ?? 0, above[i - bpp] ?? 0));
  },
];

/** `h` rows of `stride` bytes from `at` in the inflated data, their filters undone; null when the data ends early. */
function unfiltered(
  data: Uint8Array,
  at: number,
  h: number,
  stride: number,
  bpp: number,
): Uint8Array[] | null {
  const out: Uint8Array[] = [];
  let prev = new Uint8Array(stride);
  for (let y = 0; y < h; y++) {
    const from = at + y * (stride + 1);
    const undo = FILTERS[data[from] ?? 0];
    if (from + stride + 1 > data.length || undo === undefined) return null;
    const row = data.slice(from + 1, from + 1 + stride);
    undo(row, prev, bpp);
    out.push(row);
    prev = row;
  }
  return out;
}

/** `from`'s pixel i copied to pixel j of `to`, both packed rows of `bits` bits a pixel. */
function copyAt(from: Uint8Array, i: number, to: Uint8Array, j: number, bits: number): void {
  if (bits >= 8) {
    const n = bits >> 3;
    to.set(from.subarray(i * n, i * n + n), j * n);
    return;
  }
  const v = ((from[(i * bits) >> 3] ?? 0) >> (8 - bits - ((i * bits) & 7))) & ((1 << bits) - 1);
  const k = j * bits;
  to[k >> 3] = (to[k >> 3] ?? 0) | (v << (8 - bits - (k & 7)));
}

/** An interlaced PNG's seven passes put together into full rows. */
function deinterlaced(
  data: Uint8Array,
  w: number,
  h: number,
  bits: number,
  bpp: number,
): Uint8Array[] | null {
  const stride = (n: number): number => Math.ceil((n * bits) / 8);
  const full = Array.from({ length: h }, () => new Uint8Array(stride(w)));
  let at = 0;
  for (const [x0, y0, dx, dy] of PASSES) {
    const [pw, ph] = [Math.ceil((w - x0) / dx), Math.ceil((h - y0) / dy)];
    if (pw <= 0 || ph <= 0) continue;
    const rows = unfiltered(data, at, ph, stride(pw), bpp);
    if (rows === null) return null;
    at += ph * (stride(pw) + 1);
    rows.forEach((row, k) => {
      const to = full[y0 + k * dy];
      if (to !== undefined) for (let i = 0; i < pw; i++) copyAt(row, i, to, x0 + i * dx, bits);
    });
  }
  return full;
}

function pngImage(png: Uint8Array): Image | null {
  if (png.length < 33 || SIGNATURE.some((v, i) => png[i] !== v)) return null;
  const view = new DataView(png.buffer, png.byteOffset, png.byteLength);
  const idat: Uint8Array[] = [];
  let [w, h, depth, type, interlace] = [0, 0, 0, 0, 0];
  let palette: Uint8Array = new Uint8Array(0);
  let alphas: Uint8Array = new Uint8Array(0);
  let icc: Uint8Array | null = null;
  for (let at = 8; at + 8 <= png.length;) {
    const len = view.getUint32(at);
    const kind = String.fromCharCode(...png.subarray(at + 4, at + 8));
    const data = png.subarray(at + 8, at + 8 + len);
    if (kind === "IHDR") {
      [w, h, depth, type, interlace] = [
        view.getUint32(at + 8),
        view.getUint32(at + 12),
        data[8] ?? 0,
        data[9] ?? 0,
        data[12] ?? 0,
      ];
    } else if (kind === "PLTE") palette = data;
    else if (kind === "tRNS") alphas = data;
    else if (kind === "iCCP") icc = data;
    else if (kind === "IDAT") idat.push(data);
    else if (kind === "IEND") break;
    at += 12 + len;
  }
  const ch = CHANNELS[type];
  if (interlace > 1 || w === 0 || h === 0 || w * h > MOST_PIXELS || ch === undefined) return null;
  let data: Uint8Array;
  try {
    data = inflateSync(Buffer.concat(idat));
  } catch {
    // A picture whose data does not inflate is not read.
    return null;
  }
  const bits = ch * depth;
  const bpp = Math.max(1, bits >> 3);
  const rows =
    interlace === 0
      ? unfiltered(data, 0, h, Math.ceil((w * bits) / 8), bpp)
      : deinterlaced(data, w, h, bits, bpp);
  return rows === null ? null : { w, h, depth, type, palette, alphas, icc, rows };
}
