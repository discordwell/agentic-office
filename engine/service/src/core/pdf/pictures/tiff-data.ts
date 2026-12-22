// A TIFF's strips and tiles unpacked (TIFF 6.0, sections 9 to 14 and the Deflate supplement): stored as they are,
// PackBits, LZW, Deflate, with the horizontal predictor undone. Fax rows are ccitt.ts's.
import { unzlibSync } from "fflate";
import { Unread } from "./types.ts";

function packBits(b: Uint8Array, size: number): Uint8Array {
  const out = new Uint8Array(size);
  let n = 0;
  for (let i = 0; i < b.length && n < size; ) {
    const c = b[i++] ?? 0;
    if (c < 128) {
      out.set(b.subarray(i, i + Math.min(c + 1, size - n)), n);
      i += c + 1;
      n += c + 1;
    } else if (c > 128) {
      out.fill(b[i++] ?? 0, n, Math.min(size, n + 257 - c));
      n += 257 - c;
    }
  }
  return out;
}

const CLEAR = 256;
const END = 257;

/** TIFF's LZW: codes of 9 to 12 bits, the first bit highest, a code longer from one entry before its size is full. */
function lzw(b: Uint8Array, size: number): Uint8Array {
  const out = new Uint8Array(size);
  // Each entry is a run of the output: where its first copy stands, and how long it is.
  const [start, length] = [new Int32Array(4097), new Int32Array(4097)];
  let [n, next, width, last, at] = [0, 258, 9, -1, 0];
  const read = (): number => {
    const p = at >> 3;
    const three = ((b[p] ?? 0) << 16) | ((b[p + 1] ?? 0) << 8) | (b[p + 2] ?? 0);
    const v = (three >> (24 - (at & 7) - width)) & ((1 << width) - 1);
    at += width;
    return v;
  };
  let [lastAt, lastLen] = [0, 0];
  while (n < size && at + width <= b.length * 8) {
    const code = read();
    if (code === END) break;
    if (code === CLEAR) {
      [next, width, last] = [258, 9, -1];
      continue;
    }
    const from = n;
    if (code < 256) out[n++] = code;
    else {
      const known = code < next;
      if (!known && (last < 0 || code !== next)) throw new Unread("is damaged: its LZW data does not read");
      const [s, l] = known ? [start[code] ?? 0, length[code] ?? 0] : [lastAt, lastLen + 1];
      for (let k = 0; k < l && n < size; k++) out[n++] = out[s + k] ?? 0;
    }
    if (last >= 0 && next < 4096) {
      [start[next], length[next]] = [lastAt, lastLen + 1];
      next++;
    }
    if (next + 1 >= 1 << width && width < 12) width++;
    [last, lastAt, lastLen] = [code, from, n - from];
  }
  return out;
}

function inflate(b: Uint8Array, size: number): Uint8Array {
  try {
    const out = unzlibSync(b);
    if (out.length >= size) return out;
    const whole = new Uint8Array(size);
    whole.set(out);
    return whole;
  } catch {
    throw new Unread("is damaged or cut short: its picture data does not unpack");
  }
}

/** The codings read here, by TIFF's Compression number. */
export const CODINGS: Readonly<Record<number, (b: Uint8Array, size: number) => Uint8Array>> = {
  1: (b, size) => {
    const out = new Uint8Array(size);
    out.set(b.subarray(0, size));
    return out;
  },
  5: lzw,
  8: inflate,
  32946: inflate,
  32773: packBits,
};

/** Each sample stored as its difference from the one a pixel to its left (Predictor 2), put back in place. */
export function undoPredictor(rows: Uint8Array, stride: number, samples: number, bits: number, little: boolean): void {
  for (let row = 0; row + stride <= rows.length; row += stride) {
    if (bits === 8)
      for (let x = samples; x < stride; x++) rows[row + x] = ((rows[row + x] ?? 0) + (rows[row + x - samples] ?? 0)) & 0xff;
    if (bits !== 16) continue;
    const v = new DataView(rows.buffer, rows.byteOffset + row, stride);
    for (let x = samples * 2; x + 1 < stride; x += 2)
      v.setUint16(x, (v.getUint16(x, little) + v.getUint16(x - samples * 2, little)) & 0xffff, little);
  }
}

const REVERSED = Uint8Array.from({ length: 256 }, (_, v) => {
  let r = 0;
  for (let k = 0; k < 8; k++) if ((v >> k) & 1) r |= 0x80 >> k;
  return r;
});
/** FillOrder 2: each byte's lowest bit is its first pixel. */
export const reversedBits = (b: Uint8Array): Uint8Array => b.map((v) => REVERSED[v] ?? 0);
