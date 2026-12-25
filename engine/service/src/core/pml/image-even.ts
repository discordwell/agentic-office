// Whether an image looks the same however far it is stretched one way, as a vertical gradient drawn as a wide band
// does: every row one colour ("across": nothing changes left to right), every column one colour ("down"), or one
// colour throughout ("both"). Read from an 8-bit PNG's rows as they inflate, stopping at the first row that settles
// it; any other image is null.
import { Unzlib } from "fflate";

export type Even = "across" | "down" | "both";

/** Channel steps up to this are one colour: a gradient's dither, not a feature (inferred). */
const STEP = 3;
/** Bytes inflated at a time, so that an image in one long chunk is left at the row that settles it too. */
const SLICE = 16_384;
const SIGNATURE = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
/** Bytes a pixel by colour type: grey, RGB, palette, grey and alpha, RGBA. */
const BPP: Readonly<Record<number, number>> = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 };

const paeth = (a: number, b: number, c: number): number => {
  const p = a + b - c;
  const pa = Math.abs(p - a);
  const pb = Math.abs(p - b);
  const pc = Math.abs(p - c);
  if (pa <= pb && pa <= pc) return a;
  return pb <= pc ? b : c;
};

/** The image's rows, unfiltered one by one; `row` returns false to stop. */
class Rows {
  private raw = new Uint8Array(0);
  private prev: Uint8Array;
  private y = 0;
  private readonly stride: number;
  private readonly bpp: number;
  private readonly row: (line: Uint8Array, y: number) => boolean;
  stopped = false;
  constructor(stride: number, bpp: number, row: (line: Uint8Array, y: number) => boolean) {
    this.stride = stride;
    this.bpp = bpp;
    this.row = row;
    this.prev = new Uint8Array(stride);
  }

  /** The filter's part added to each byte of the line, which holds the file's bytes. */
  private unfilter(line: Uint8Array, type: number): void {
    const { bpp, prev, stride } = this;
    for (let x = 0; x < stride; x++) {
      const left = x < bpp ? 0 : (line[x - bpp] ?? 0);
      const up = prev[x] ?? 0;
      const add = type === 1 ? left : type === 2 ? up : type === 3 ? (left + up) >> 1 : paeth(left, up, x < bpp ? 0 : (prev[x - bpp] ?? 0));
      line[x] = (line[x] ?? 0) + add;
    }
  }

  take(chunk: Uint8Array): void {
    const joined = new Uint8Array(this.raw.length + chunk.length);
    joined.set(this.raw);
    joined.set(chunk, this.raw.length);
    let at = 0;
    while (!this.stopped && at + 1 + this.stride <= joined.length) {
      const type = joined[at] ?? 0;
      const line = joined.slice(at + 1, at + 1 + this.stride);
      if (type > 0 && type < 5) this.unfilter(line, type);
      at += 1 + this.stride;
      this.prev = line;
      if (!this.row(line, this.y++)) this.stopped = true;
    }
    this.raw = joined.slice(at);
  }
}

/** The PNG's header and data chunks; null for another format or a depth other than 8. */
function chunks(png: Uint8Array): { w: number; type: number; idat: Uint8Array[] } | null {
  if (!SIGNATURE.every((b, i) => png[i] === b)) return null;
  const view = new DataView(png.buffer, png.byteOffset, png.byteLength);
  const idat: Uint8Array[] = [];
  let head: { w: number; type: number } | null = null;
  for (let at = 8; at + 8 <= png.length;) {
    const len = view.getUint32(at);
    const type = String.fromCharCode(...png.subarray(at + 4, at + 8));
    if (type === "IHDR") {
      if (png[at + 16] !== 8 || png[at + 20] !== 0) return null;
      head = { w: view.getUint32(at + 8), type: png[at + 17] ?? -1 };
    } else if (type === "IDAT") idat.push(png.subarray(at + 8, at + 8 + len));
    at += 12 + len;
  }
  return head === null ? null : { ...head, idat };
}

/** An image's answer by its bytes, which a draft's later reads share while the part is unchanged. */
const SEEN = new WeakMap<Uint8Array, Even | null>();

export function evenAxis(png: Uint8Array): Even | null {
  const seen = SEEN.get(png);
  if (seen !== undefined) return seen;
  const even = readEven(png);
  SEEN.set(png, even);
  return even;
}

function readEven(png: Uint8Array): Even | null {
  const c = chunks(png);
  const bpp = c === null ? undefined : BPP[c.type];
  if (c === null || bpp === undefined || c.w === 0) return null;
  const step = c.type === 3 ? 0 : STEP;
  const stride = c.w * bpp;
  let first: Uint8Array | null = null;
  let across = true;
  let down = true;
  const near = (a: number | undefined, b: number | undefined): boolean =>
    Math.abs((a ?? 0) - (b ?? 0)) <= step;
  const rows = new Rows(stride, bpp, (line) => {
    const top = (first ??= line);
    for (let x = bpp; across && x < stride; x++) across = near(line[x], line[x % bpp]);
    for (let x = 0; down && x < stride; x++) down = near(line[x], top[x]);
    return across || down;
  });
  try {
    const z = new Unzlib((out) => rows.take(out));
    for (const [i, d] of c.idat.entries()) {
      for (let at = 0; !rows.stopped && at < d.length; at += SLICE) z.push(d.subarray(at, at + SLICE), i === c.idat.length - 1 && at + SLICE >= d.length);
    }
  } catch {
    return null;
  }
  if (across && down) return "both";
  return across ? "across" : down ? "down" : null;
}
