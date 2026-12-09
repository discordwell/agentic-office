// Where a picture's ink is: the part of its image that is neither near white nor see-through, as a share of the image
// on each side. A margin kept to a picture's frame says nothing of a code or a logo drawn with a white border. PNG
// only; any other image, an interlaced PNG and one of more than 25 million pixels give null.
import { inflateSync } from "node:zlib";
import { iccProfile, type FromDevice } from "./icc.ts";

/** The share of the image's width or height on each side that holds no ink, 0 to 1. */
export interface Blank {
  readonly l: number;
  readonly t: number;
  readonly r: number;
  readonly b: number;
}

const SIGNATURE = [137, 80, 78, 71, 13, 10, 26, 10];
const CHANNELS: Readonly<Record<number, number>> = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 };
/** A pixel any of whose colours is darker than this, and that is not mostly see-through, is ink. */
const WHITE = 235;
const CLEAR = 32;

interface Png {
  readonly w: number;
  readonly h: number;
  readonly depth: number;
  readonly type: number;
  readonly palette: Uint8Array;
  readonly alphas: Uint8Array;
  readonly data: Uint8Array;
  /** The iCCP chunk's data, or null. */
  readonly icc: Uint8Array | null;
}

function chunks(png: Uint8Array): Png | null {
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
  if (interlace !== 0 || w === 0 || h === 0 || w * h > 25_000_000 || CHANNELS[type] === undefined)
    return null;
  return { w, h, depth, type, palette, alphas, data: inflateSync(Buffer.concat(idat)), icc };
}

const paeth = (a: number, b: number, c: number): number => {
  const p = a + b - c;
  const [pa, pb, pc] = [Math.abs(p - a), Math.abs(p - b), Math.abs(p - c)];
  return pa <= pb && pa <= pc ? a : pb <= pc ? b : c;
};

/** The rows with their filters undone. */
function rows(png: Png, stride: number, bpp: number): Uint8Array[] | null {
  const out: Uint8Array[] = [];
  let prev = new Uint8Array(stride);
  for (let y = 0; y < png.h; y++) {
    const from = y * (stride + 1);
    if (from + stride + 1 > png.data.length) return null;
    const filter = png.data[from] ?? 0;
    const row = png.data.slice(from + 1, from + 1 + stride);
    for (let i = 0; i < stride; i++) {
      const [a, b, c] = [
        i >= bpp ? (row[i - bpp] ?? 0) : 0,
        prev[i] ?? 0,
        i >= bpp ? (prev[i - bpp] ?? 0) : 0,
      ];
      const add = [0, a, b, (a + b) >> 1, paeth(a, b, c)][filter];
      if (add === undefined) return null;
      row[i] = ((row[i] ?? 0) + add) & 255;
    }
    out.push(row);
    prev = row;
  }
  return out;
}

/** Each sample of a row as 0 to 255. */
function samples(row: Uint8Array, png: Png, n: number): number[] {
  const out: number[] = [];
  if (png.depth >= 8) {
    const step = png.depth / 8;
    for (let i = 0; i < n; i++) out.push(row[i * step] ?? 0);
    return out;
  }
  const max = (1 << png.depth) - 1;
  for (let i = 0; i < n; i++) {
    const bit = i * png.depth;
    const v = ((row[bit >> 3] ?? 0) >> (8 - png.depth - (bit & 7))) & max;
    out.push(png.type === 3 ? v : Math.round((v * 255) / max));
  }
  return out;
}

/** Whether the pixel whose samples start at k is ink. */
function inked(s: readonly number[], k: number, png: Png): boolean {
  const v = (i: number): number => s[k + i] ?? 0;
  if (png.type === 3) {
    const p = v(0);
    const alpha = png.alphas[p] ?? 255;
    const rgb = [png.palette[p * 3] ?? 0, png.palette[p * 3 + 1] ?? 0, png.palette[p * 3 + 2] ?? 0];
    return alpha > CLEAR && rgb.some((c) => c < WHITE);
  }
  if (png.type === 0) return v(0) < WHITE;
  if (png.type === 4) return v(1) > CLEAR && v(0) < WHITE;
  if (png.type === 2) return [v(0), v(1), v(2)].some((c) => c < WHITE);
  return v(3) > CLEAR && [v(0), v(1), v(2)].some((c) => c < WHITE);
}

/** A PNG's ink by column: the first and last row with ink in each column, -1 in a column with none. */
export interface Columns {
  readonly w: number;
  readonly h: number;
  readonly top: Int32Array;
  readonly bottom: Int32Array;
}

/** The ink of each column of a PNG, or null for an image this cannot read. */
export function inkColumns(bytes: Uint8Array): Columns | null {
  const png = chunks(bytes);
  if (png === null) return null;
  const ch = CHANNELS[png.type] ?? 1;
  const bits = ch * png.depth;
  const stride = Math.ceil((png.w * bits) / 8);
  const all = rows(png, stride, Math.max(1, bits >> 3));
  if (all === null) return null;
  const top = new Int32Array(png.w).fill(-1);
  const bottom = new Int32Array(png.w).fill(-1);
  all.forEach((row, y) => {
    const s = samples(row, png, png.w * ch);
    for (let x = 0; x < png.w; x++)
      if (inked(s, x * ch, png)) {
        if (top[x] === -1) top[x] = y;
        bottom[x] = y;
      }
  });
  return { w: png.w, h: png.h, top, bottom };
}

/** The first and last row with ink in columns from..to (shares of the width), or null when they hold none. */
export function inkRows(
  c: Columns,
  from: number,
  to: number,
): { top: number; bottom: number } | null {
  const [a, b] = [Math.max(0, Math.floor(from * c.w)), Math.min(c.w - 1, Math.ceil(to * c.w) - 1)];
  let [top, bottom] = [c.h, -1];
  for (let x = a; x <= b; x++)
    if ((c.top[x] ?? -1) >= 0)
      [top, bottom] = [Math.min(top, c.top[x] ?? top), Math.max(bottom, c.bottom[x] ?? bottom)];
  return bottom < 0 ? null : { top: top / c.h, bottom: (bottom + 1) / c.h };
}

/** A region of an image as shares of its width and height, 0 to 1. */
export interface Share {
  readonly x0: number;
  readonly y0: number;
  readonly x1: number;
  readonly y1: number;
}

/**
 * A decoded image's mean colour over a region, RRGGBB, with the share of the region it covers; null where the region
 * holds no pixel.
 */
export type MeanColour = (r: Share) => { readonly rgb: string; readonly cover: number } | null;

/** The profile an iCCP chunk holds (its name, a zero byte, the method 0 and the profile deflated), or null. */
function profileIn(png: Png): FromDevice | null {
  const end = png.icc?.indexOf(0) ?? -1;
  if (png.icc === null || end < 1 || png.icc[end + 1] !== 0) return null;
  const channels = png.type === 0 || png.type === 4 ? 1 : 3;
  try {
    return iccProfile(inflateSync(png.icc.subarray(end + 2), { maxOutputLength: 1 << 24 }), channels);
  } catch {
    // A profile that does not inflate is not read; the picture is read without it.
    return null;
  }
}

/**
 * A PNG decoded once, for its mean colour over regions, its see-through pixels left out, through the ICC profile it
 * carries where icc.ts reads it; null for an image this cannot read.
 */
export function pixelsOf(bytes: Uint8Array): MeanColour | null {
  const png = chunks(bytes);
  if (png === null) return null;
  const profile = profileIn(png);
  const ch = CHANNELS[png.type] ?? 1;
  const bits = ch * png.depth;
  const all = rows(png, Math.ceil((png.w * bits) / 8), Math.max(1, bits >> 3));
  if (all === null) return null;
  const at = (v: number, n: number): number => Math.min(n, Math.max(0, Math.round(v * n)));
  return (r) => {
    const [xa, xb, ya, yb] = [at(r.x0, png.w), at(r.x1, png.w), at(r.y0, png.h), at(r.y1, png.h)];
    const sum = [0, 0, 0];
    let [n, seen] = [0, 0];
    for (let y = ya; y < Math.max(yb, ya + 1) && y < png.h; y++) {
      const s = samples(all[y] ?? new Uint8Array(0), png, png.w * ch);
      for (let x = xa; x < Math.max(xb, xa + 1) && x < png.w; x++) {
        seen++;
        const px = rgbaOf(s, x * ch, png);
        if (px[3] <= CLEAR) continue;
        for (const k of [0, 1, 2]) sum[k] = (sum[k] ?? 0) + (px[k] ?? 0);
        n++;
      }
    }
    if (seen === 0) return null;
    const mean = sum.map((v) => (n === 0 ? 255 : v / n));
    const device = (png.type === 0 || png.type === 4 ? mean.slice(0, 1) : mean).map((v) => v / 255);
    const rgb = (profile === null || n === 0 ? mean : profile(device))
      .map((v) =>
        Math.round(v)
          .toString(16)
          .padStart(2, "0")
          .toUpperCase(),
      )
      .join("");
    return { rgb, cover: n / seen };
  };
}

/** The pixel whose samples start at k, as red, green, blue and alpha, each 0 to 255. */
function rgbaOf(s: readonly number[], k: number, png: Png): [number, number, number, number] {
  const v = (i: number): number => s[k + i] ?? 0;
  if (png.type === 3) {
    const p = v(0);
    return [
      png.palette[p * 3] ?? 0,
      png.palette[p * 3 + 1] ?? 0,
      png.palette[p * 3 + 2] ?? 0,
      png.alphas[p] ?? 255,
    ];
  }
  if (png.type === 0) return [v(0), v(0), v(0), 255];
  if (png.type === 4) return [v(0), v(0), v(0), v(1)];
  if (png.type === 2) return [v(0), v(1), v(2), 255];
  return [v(0), v(1), v(2), v(3)];
}

/** The blank share of an image on each side, or null for one with no ink. */
export function blankOf(c: Columns): Blank | null {
  const inkedAt = [...c.top.keys()].filter((x) => (c.top[x] ?? -1) >= 0);
  const [x0, x1] = [inkedAt[0], inkedAt.at(-1)];
  const rows = inkRows(c, 0, 1);
  if (x0 === undefined || x1 === undefined || rows === null) return null;
  return {
    l: x0 / c.w,
    t: rows.top,
    r: (c.w - 1 - x1) / c.w,
    b: 1 - rows.bottom,
  };
}
