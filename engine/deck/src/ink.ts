// Where a picture's ink is: the part of its image that is neither near white nor see-through, as a share of the image
// on each side. A margin kept to a picture's frame says nothing of a code or a logo drawn with a white border. A PNG,
// interlaced or not, or a GIF (raster.ts); any other image gives null.
import { inflateSync } from "node:zlib";
import { oncePerPicture } from "@agentic-office/service/core/pml";
import { iccProfile, type FromDevice } from "./icc.ts";
import { CHANNELS, imageOf, type Image } from "./raster.ts";

/** The share of the image's width or height on each side that holds no ink, 0 to 1. */
export interface Blank {
  readonly l: number;
  readonly t: number;
  readonly r: number;
  readonly b: number;
}

/** A pixel any of whose colours is darker than this, and that is not mostly see-through, is ink. */
const WHITE = 235;
const CLEAR = 32;

/** Whether the pixel at `x` of a row is ink. */
function inkIn(png: Image): (row: Uint8Array, x: number) => boolean {
  const { depth, type } = png;
  const ch = CHANNELS[type] ?? 1;
  if (depth < 8) {
    // A grey or a palette's number, several to a byte.
    const max = (1 << depth) - 1;
    const isInk = Array.from({ length: max + 1 }, (_, v) => (type === 3 ? inPalette(png, v) : Math.round((v * 255) / max) < WHITE));
    return (row, x) => isInk[((row[(x * depth) >> 3] ?? 0) >> (8 - depth - ((x * depth) & 7))) & max] === true;
  }
  if (type === 3) {
    const isInk = Array.from({ length: 256 }, (_, v) => inPalette(png, v));
    return (row, x) => isInk[row[x] ?? 0] === true;
  }
  const step = depth / 8;
  const [colours, alpha] = [type === 0 || type === 4 ? 1 : 3, type === 4 || type === 6];
  return (row, x) => {
    const at = x * ch * step;
    if (alpha && (row[at + colours * step] ?? 0) <= CLEAR) return false;
    for (let c = 0; c < colours; c++) if ((row[at + c * step] ?? 0) < WHITE) return true;
    return false;
  };
}
const inPalette = ({ palette, alphas }: Image, v: number): boolean =>
  (alphas[v] ?? 255) > CLEAR && [0, 1, 2].some((c) => (palette[v * 3 + c] ?? 0) < WHITE);

/** An image's ink by column: the first and last row with ink in each column, -1 in a column with none. */
export interface Columns {
  readonly w: number;
  readonly h: number;
  readonly top: Int32Array;
  readonly bottom: Int32Array;
}

/** The ink of each column of an image, or null for an image this cannot read. */
export const inkColumns: (bytes: Uint8Array) => Columns | null = oncePerPicture((bytes) => {
  const png = imageOf(bytes);
  if (png === null) return null;
  const isInk = inkIn(png);
  const top = new Int32Array(png.w).fill(-1);
  const bottom = new Int32Array(png.w).fill(-1);
  // From above for the first row, then from below for the last, until each column has its own.
  let left = png.w;
  for (let y = 0; y < png.rows.length && left > 0; y++) {
    const row = png.rows[y];
    if (row !== undefined) for (let x = 0; x < png.w; x++) if (top[x] === -1 && isInk(row, x)) [top[x], left] = [y, left - 1];
  }
  left = png.w - left;
  for (let y = png.rows.length - 1; y >= 0 && left > 0; y--) {
    const row = png.rows[y];
    if (row !== undefined) for (let x = 0; x < png.w; x++) if (bottom[x] === -1 && top[x] !== -1 && isInk(row, x)) [bottom[x], left] = [y, left - 1];
  }
  return { w: png.w, h: png.h, top, bottom };
});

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

/** Each sample of a row as 0 to 255. */
function samples(row: Uint8Array, png: Image, n: number): number[] {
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

/**
 * A decoded image's mean colour over a region, RRGGBB, with the share of the region it covers; null where the region
 * holds no pixel.
 */
export type MeanColour = (r: Share) => { readonly rgb: string; readonly cover: number } | null;

/** The profile an iCCP chunk holds (its name, a zero byte, the method 0 and the profile deflated), or null. */
function profileIn(png: Image): FromDevice | null {
  const end = png.icc?.indexOf(0) ?? -1;
  if (png.icc === null || end < 1 || png.icc[end + 1] !== 0) return null;
  const channels = png.type === 0 || png.type === 4 ? 1 : 3;
  try {
    return iccProfile(
      inflateSync(png.icc.subarray(end + 2), { maxOutputLength: 1 << 24 }),
      channels,
    );
  } catch {
    // A profile that does not inflate is not read; the picture is read without it.
    return null;
  }
}

/**
 * An image decoded once, for its mean colour over regions, its see-through pixels left out, through the ICC profile
 * it carries where icc.ts reads it; null for an image this cannot read.
 */
export function pixelsOf(bytes: Uint8Array): MeanColour | null {
  const png = imageOf(bytes);
  if (png === null) return null;
  const profile = profileIn(png);
  const ch = CHANNELS[png.type] ?? 1;
  const all = png.rows;
  const at = (v: number, n: number): number => Math.min(n, Math.max(0, Math.round(v * n)));
  return (r) => {
    const [xa, xb, ya, yb] = [at(r.x0, png.w), at(r.x1, png.w), at(r.y0, png.h), at(r.y1, png.h)];
    const sum = [0, 0, 0];
    let [n, seen] = [0, 0];
    for (let y = ya; y < Math.max(yb, ya + 1) && y < png.h; y++) {
      const row = all[y] ?? new Uint8Array(0);
      const s = png.depth === 8 ? row : samples(row, png, png.w * ch);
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
      .map((v) => Math.round(v).toString(16).padStart(2, "0").toUpperCase())
      .join("");
    return { rgb, cover: n / seen };
  };
}

/** The pixel whose samples start at k, as red, green, blue and alpha, each 0 to 255. */
function rgbaOf(s: ArrayLike<number>, k: number, png: Image): [number, number, number, number] {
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
