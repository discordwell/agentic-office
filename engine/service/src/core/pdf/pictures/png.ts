// A PNG for a PDF's page (ISO/IEC 15948). Its deflated rows are the ones a PDF holds, so a picture with no
// transparency goes in as it is; one with any is laid on white, the page's own colour, and one stored interlaced is
// put in row order, both at 8 bits a colour.
import { unzlibSync, zlibSync } from "fflate";
import { unfilter } from "../projection/png.ts";
import { joined, pngRows } from "./bytes.ts";
import { orientationOf, tiffHead } from "./ifd.ts";
import { profileFor } from "./jpeg.ts";
import { Unread, type ImageSpace, type Orientation, type PageImage } from "./types.ts";

type Bits = PageImage["bits"];

interface Head {
  readonly w: number;
  readonly h: number;
  readonly bits: Bits;
  /** 0 grey, 2 colour, 3 palette, 4 grey with alpha, 6 colour with alpha. */
  readonly type: number;
  readonly interlaced: boolean;
}

interface Chunks {
  readonly head: Head;
  readonly idat: Uint8Array;
  readonly palette: Uint8Array | null;
  /** tRNS: a palette's alphas, or the one grey or colour that is clear. */
  readonly clear: Uint8Array | null;
  readonly icc: Uint8Array | null;
  readonly orientation: Orientation;
}

const CHANNELS: Readonly<Record<number, number>> = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 };
const BITS: ReadonlySet<number> = new Set([1, 2, 4, 8, 16]);

function headOf(d: Uint8Array): Head {
  const v = new DataView(d.buffer, d.byteOffset, d.byteLength);
  const [bits, type] = [d[8] ?? 0, d[9] ?? 0];
  if (d.length < 13 || !BITS.has(bits) || CHANNELS[type] === undefined) throw new Unread("is damaged: its PNG header does not read");
  const head = { w: v.getUint32(0), h: v.getUint32(4), bits: bits as Bits, type, interlaced: d[12] === 1 };
  if (head.w === 0 || head.h === 0) throw new Unread("holds no picture");
  return head;
}

/** iCCP: a name, a zero, the method, then the profile deflated. */
function profile(d: Uint8Array, channels: number): Uint8Array | null {
  try {
    return profileFor(unzlibSync(d.subarray(d.indexOf(0) + 2)), channels);
  } catch {
    return null;
  }
}

/** eXIf holds a TIFF directory, as a JPEG's EXIF does. */
function standing(d: Uint8Array | undefined): Orientation {
  try {
    const head = d === undefined ? null : tiffHead(d);
    return head === null ? 1 : orientationOf(head.read(head.first));
  } catch {
    return 1;
  }
}

function chunksOf(b: Uint8Array): Chunks {
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  const found = new Map<string, Uint8Array>();
  const idat: Uint8Array[] = [];
  for (let at = 8; at + 12 <= b.length; ) {
    const n = v.getUint32(at);
    const name = String.fromCharCode(...b.subarray(at + 4, at + 8));
    const data = b.subarray(at + 8, at + 8 + n);
    if (name === "IDAT") idat.push(data);
    else if (name === "IEND") break;
    else found.set(name, data);
    at += 12 + n;
  }
  const head = headOf(found.get("IHDR") ?? new Uint8Array(0));
  const palette = found.get("PLTE") ?? null;
  if (head.type === 3 && palette === null) throw new Unread("is damaged: its palette is missing");
  const icc = found.get("iCCP");
  return {
    head,
    idat: joined(idat),
    palette,
    clear: found.get("tRNS") ?? null,
    orientation: standing(found.get("eXIf")),
    icc: icc === undefined || head.type === 3 ? null : profile(icc, head.type === 0 || head.type === 4 ? 1 : 3),
  };
}

const strideOf = (w: number, h: Head): number => Math.ceil((w * (CHANNELS[h.type] ?? 1) * h.bits) / 8);
const perPixel = (h: Head): number => Math.max(1, ((CHANNELS[h.type] ?? 1) * h.bits) >> 3);

function inflated(c: Chunks, wanted: number): Uint8Array {
  let raw: Uint8Array;
  try {
    raw = unzlibSync(c.idat);
  } catch {
    throw new Unread("is damaged or cut short: its picture data does not unpack");
  }
  if (raw.length < wanted) throw new Unread("is cut short: its picture data ends early");
  return raw;
}

/** Adam7's passes: the first column and row of each, and its steps across and down. */
const PASSES = [
  [0, 0, 8, 8],
  [4, 0, 8, 8],
  [0, 4, 4, 8],
  [2, 0, 4, 4],
  [0, 2, 2, 4],
  [1, 0, 2, 2],
  [0, 1, 1, 2],
] as const;

/** One unfiltered block of rows and where its pixels stand in the picture. */
interface Block {
  readonly rows: Uint8Array;
  readonly w: number;
  readonly h: number;
  readonly at: readonly [number, number, number, number];
}

function blocksOf(c: Chunks): Block[] {
  const { head } = c;
  const passes = (head.interlaced ? PASSES : ([[0, 0, 1, 1]] as const)).flatMap((at) => {
    const [w, h] = [Math.ceil((head.w - at[0]) / at[2]), Math.ceil((head.h - at[1]) / at[3])];
    return w <= 0 || h <= 0 ? [] : [{ w, h, at, stride: strideOf(w, head) }];
  });
  const raw = inflated(c, passes.reduce((n, p) => n + p.h * (p.stride + 1), 0));
  let from = 0;
  return passes.map((p) => {
    const part = raw.subarray(from, (from += p.h * (p.stride + 1)));
    return { rows: unfilter(part, p.h, p.stride, perPixel(head)), w: p.w, h: p.h, at: p.at };
  });
}

/** The `i`th sample of a row at `bits` a sample: 16 bits give the first 8. */
function sample(row: Uint8Array, i: number, bits: Bits): number {
  if (bits === 8) return row[i] ?? 0;
  if (bits === 16) return row[i * 2] ?? 0;
  const per = 8 / bits;
  return ((row[Math.floor(i / per)] ?? 0) >> (8 - bits * ((i % per) + 1))) & ((1 << bits) - 1);
}

/** A stored pixel put into `px` as 8-bit red, green, blue and alpha. */
type Read = (row: Uint8Array, x: number, px: Uint8Array) => void;

/** The grey or colour tRNS names as clear, at the bits the samples are read with; null for none. */
function clearOf(c: Chunks): readonly number[] | null {
  const { type, bits } = c.head;
  if (c.clear === null || (type !== 0 && type !== 2)) return null;
  const at = (k: number): number => (bits === 16 ? (c.clear?.[k * 2] ?? 0) : (c.clear?.[k * 2 + 1] ?? 0));
  return type === 0 ? [at(0)] : [at(0), at(1), at(2)];
}

function reader(c: Chunks): Read {
  const { type, bits } = c.head;
  const full = bits < 8 ? 255 / ((1 << bits) - 1) : 1;
  const clear = clearOf(c);
  if (type === 3)
    return (row, x, px) => {
      const i = sample(row, x, bits);
      for (let k = 0; k < 3; k++) px[k] = c.palette?.[i * 3 + k] ?? 0;
      px[3] = c.clear?.[i] ?? 255;
    };
  if (type === 0 || type === 4)
    return (row, x, px) => {
      const n = type === 4 ? 2 : 1;
      const s = sample(row, x * n, bits);
      px.fill(Math.round(s * full), 0, 3);
      px[3] = type === 4 ? sample(row, x * n + 1, bits) : s === clear?.[0] ? 0 : 255;
    };
  const n = type === 6 ? 4 : 3;
  return (row, x, px) => {
    for (let k = 0; k < n; k++) px[k] = sample(row, x * n + k, bits);
    if (type === 2) px[3] = px[0] === clear?.[0] && px[1] === clear?.[1] && px[2] === clear?.[2] ? 0 : 255;
  };
}

/**
 * The whole picture in row order, a grey one as one byte a pixel, any other as three: on white, or with `clear` as it is,
 * beside how much of each pixel shows.
 */
function flat(c: Chunks, clear: boolean): { readonly rows: Uint8Array; readonly channels: 1 | 3; readonly alpha: Uint8Array } {
  const { head } = c;
  const channels = head.type === 0 || head.type === 4 ? 1 : 3;
  const rows = new Uint8Array(head.w * head.h * channels);
  const alpha = new Uint8Array(clear ? head.w * head.h : 0);
  const read = reader(c);
  const px = new Uint8Array(4);
  for (const block of blocksOf(c)) {
    const stride = strideOf(block.w, head);
    const [x0, y0, dx, dy] = block.at;
    for (let y = 0; y < block.h; y++) {
      const row = block.rows.subarray(y * stride, (y + 1) * stride);
      for (let x = 0; x < block.w; x++) {
        read(row, x, px);
        const pixel = (y0 + y * dy) * head.w + x0 + x * dx;
        const a = clear ? 255 : (px[3] ?? 255);
        if (clear) alpha[pixel] = px[3] ?? 255;
        const at = pixel * channels;
        for (let k = 0; k < channels; k++)
          rows[at + k] = a === 255 ? (px[k] ?? 0) : Math.round(((px[k] ?? 0) * a + 255 * (255 - a)) / 255);
      }
    }
  }
  return { rows, channels, alpha };
}

/** The palette on white. */
function paletteOnWhite(palette: Uint8Array, alphas: Uint8Array | null): Uint8Array {
  const rgb = palette.slice(0, palette.length - (palette.length % 3));
  for (const [i, a] of (alphas ?? new Uint8Array(0)).entries())
    for (let k = i * 3; k < i * 3 + 3 && k < rgb.length; k++) rgb[k] = Math.round(((rgb[k] ?? 0) * a + 255 * (255 - a)) / 255);
  return rgb;
}

/** `clear`: what is clear in it stays so (PageImage.alpha). */
export function readPng(b: Uint8Array, clear = false): PageImage {
  const c = chunksOf(b);
  const { head, icc } = c;
  const page = { w: head.w, h: head.h, orientation: c.orientation, tall: 1, inverted: false, cut: false } as const;
  const mixed = head.interlaced || head.type === 4 || head.type === 6 || clearOf(c) !== null;
  if (mixed || (clear && c.clear !== null)) {
    const { rows, channels, alpha } = flat(c, clear);
    const seen = alpha.some((a) => a < 255) ? { alpha: zlibSync(alpha) } : {};
    const space: ImageSpace = { t: channels === 1 ? "gray" : "rgb", icc };
    return { ...page, ...seen, bits: 8, space, data: { t: "png_rows", bytes: pngRows(rows, head.w * channels, channels) } };
  }
  inflated(c, head.h * (strideOf(head.w, head) + 1));
  const space: ImageSpace =
    head.type === 3
      ? { t: "indexed", rgb: paletteOnWhite(c.palette ?? new Uint8Array(0), c.clear) }
      : { t: head.type === 0 ? "gray" : "rgb", icc };
  return { ...page, bits: head.bits, space, data: { t: "png_rows", bytes: c.idat } };
}
