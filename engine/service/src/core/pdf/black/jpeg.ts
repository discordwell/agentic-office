// Pixels written as a JPEG (ITU T.81, baseline), for a photograph whose pixels were changed: as it was one before, it is
// about as large as one again. Its colours are kept at full size, so letters in it stay sharp.
const ZIGZAG = [
  0, 1, 8, 16, 9, 2, 3, 10, 17, 24, 32, 25, 18, 11, 4, 5, 12, 19, 26, 33, 40, 48, 41, 34, 27, 20, 13, 6, 7, 14, 21, 28,
  35, 42, 49, 56, 57, 50, 43, 36, 29, 22, 15, 23, 30, 37, 44, 51, 58, 59, 52, 45, 38, 31, 39, 46, 53, 60, 61, 54, 47, 55, 62, 63,
];
/** The standard's own tables (annex K), in rows: how coarse each part of a block is, for its light and for its colour. */
const LIGHT = [
  16, 11, 10, 16, 24, 40, 51, 61, 12, 12, 14, 19, 26, 58, 60, 55, 14, 13, 16, 24, 40, 57, 69, 56, 14, 17, 22, 29, 51, 87, 80, 62,
  18, 22, 37, 56, 68, 109, 103, 77, 24, 35, 55, 64, 81, 104, 113, 92, 49, 64, 78, 87, 103, 121, 120, 101, 72, 92, 95, 98, 112, 100, 103, 99,
];
const COLOUR = [
  17, 18, 24, 47, 99, 99, 99, 99, 18, 21, 26, 66, 99, 99, 99, 99, 24, 26, 56, 99, 99, 99, 99, 99, 47, 66, 99, 99, 99, 99, 99, 99,
  ...Array.from({ length: 32 }, () => 99),
];
/** How many codes there are of each length, and what they stand for. */
const DC = [[0, 1, 5, 1, 1, 1, 1, 1, 1, 0, 0, 0, 0, 0, 0, 0], [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11]] as const;
const AC_COUNTS = [0, 2, 1, 3, 3, 2, 4, 3, 5, 5, 4, 4, 0, 0, 1, 0x7d];
const AC_VALUES = [
  ..."0102030004110512213141061351610722711432 8191a1082342b1c11552d1f02433627282090a161718191a25262728292a3435363738393a434445464748494a535455565758595a636465666768696a737475767778797a838485868788898a92939495969798999aa2a3a4a5a6a7a8a9aab2b3b4b5b6b7b8b9bac2c3c4c5c6c7c8c9cad2d3d4d5d6d7d8d9dae1e2e3e4e5e6e7e8e9eaf1f2f3f4f5f6f7f8f9fa"
    .replace(" ", "")
    .matchAll(/../gu),
].map((m) => Number.parseInt(m[0], 16));

type Codes = readonly { readonly code: number; readonly bits: number }[];
function codesOf(counts: readonly number[], values: readonly number[]): Codes {
  const out: { code: number; bits: number }[] = [];
  let [code, k] = [0, 0];
  counts.forEach((n, i) => {
    for (let j = 0; j < n; j++) out[values[k++] ?? 0] = { code: code++, bits: i + 1 };
    code <<= 1;
  });
  return out;
}

/** 1 is the best there is, 100 what annex K has; this is what a camera keeps. */
const COARSE = 12;
const scaled = (table: readonly number[]): number[] => table.map((q) => Math.max(1, Math.min(255, Math.round((q * COARSE) / 100))));

class Bits {
  private out = new Uint8Array(1 << 16);
  private n = 0;
  private held = 0;
  private count = 0;
  byte(b: number): void {
    if (this.n === this.out.length) {
      const more = new Uint8Array(2 * this.n);
      more.set(this.out);
      this.out = more;
    }
    this.out[this.n++] = b;
  }
  bytes(...all: readonly number[]): void {
    for (const b of all) this.byte(b);
  }
  put(value: number, bits: number): void {
    for (let i = bits - 1; i >= 0; i--) {
      this.held = (this.held << 1) | ((value >> i) & 1);
      if (++this.count < 8) continue;
      this.byte(this.held);
      if (this.held === 0xff) this.byte(0);
      [this.held, this.count] = [0, 0];
    }
  }
  end(): Uint8Array {
    if (this.count > 0) this.put((1 << (8 - this.count)) - 1, 8 - this.count);
    this.bytes(0xff, 0xd9);
    return this.out.slice(0, this.n);
  }
}

const COS = Array.from({ length: 64 }, (_, k) => Math.cos(((2 * (k & 7) + 1) * (k >> 3) * Math.PI) / 16) * ((k >> 3) === 0 ? Math.SQRT1_2 : 1) * 0.5);
/** A block's waves, its rows first and then its columns. */
function waves(block: Float64Array, mid: Float64Array, out: Float64Array): void {
  for (let y = 0; y < 8; y++)
    for (let u = 0; u < 8; u++) {
      let sum = 0;
      for (let x = 0; x < 8; x++) sum += (block[8 * y + x] ?? 0) * (COS[8 * u + x] ?? 0);
      mid[8 * y + u] = sum;
    }
  for (let u = 0; u < 8; u++)
    for (let v = 0; v < 8; v++) {
      let sum = 0;
      for (let y = 0; y < 8; y++) sum += (mid[8 * y + u] ?? 0) * (COS[8 * v + y] ?? 0);
      out[8 * v + u] = sum;
    }
}

/** `rgb`: three bytes a pixel, rows from the top. `grey`: only its light is written. */
export function jpegOf(rgb: Uint8Array, w: number, h: number, grey: boolean): Uint8Array {
  const b = new Bits();
  const tables = grey ? [scaled(LIGHT)] : [scaled(LIGHT), scaled(COLOUR)];
  const parts = grey ? [0] : [0, 1, 1];
  const word = (n: number): [number, number] => [n >> 8, n & 0xff];
  b.bytes(0xff, 0xd8, 0xff, 0xe0, 0, 16, 0x4a, 0x46, 0x49, 0x46, 0, 1, 1, 0, 0, 1, 0, 1, 0, 0);
  tables.forEach((t, id) => b.bytes(0xff, 0xdb, 0, 67, id, ...ZIGZAG.map((z) => t[z] ?? 1)));
  b.bytes(0xff, 0xc0, ...word(8 + 3 * parts.length), 8, ...word(h), ...word(w), parts.length, ...parts.flatMap((t, i) => [i + 1, 0x11, t]));
  // One pair of codes serves light and colour.
  b.bytes(0xff, 0xc4, ...word(3 + 16 + DC[1].length), 0x00, ...DC[0], ...DC[1]);
  b.bytes(0xff, 0xc4, ...word(3 + 16 + AC_VALUES.length), 0x10, ...AC_COUNTS, ...AC_VALUES);
  b.bytes(0xff, 0xda, ...word(6 + 2 * parts.length), parts.length, ...parts.flatMap((_, i) => [i + 1, 0x00]), 0, 63, 0);
  const [dc, ac] = [codesOf(DC[0], DC[1]), codesOf(AC_COUNTS, AC_VALUES)];
  const sign = (n: number): { readonly bits: number; readonly value: number } => {
    const bits = n === 0 ? 0 : 32 - Math.clz32(Math.abs(n));
    return { bits, value: n < 0 ? n + (1 << bits) - 1 : n };
  };
  const put = (code: { readonly code: number; readonly bits: number } | undefined): void => {
    if (code === undefined) throw new Error("a JPEG code that is not in its table");
    b.put(code.code, code.bits);
  };
  const last = parts.map(() => 0);
  const [block, mid, out] = [new Float64Array(64), new Float64Array(64), new Float64Array(64)];
  const mix = [[0.299, 0.587, 0.114], [-0.168736, -0.331264, 0.5], [0.5, -0.418688, -0.081312]] as const;
  for (let top = 0; top < h; top += 8)
    for (let left = 0; left < w; left += 8)
      for (const [i, table] of parts.entries()) {
        const [r, g, bl] = mix[i] ?? mix[0];
        for (let k = 0; k < 64; k++) {
          const at = 3 * (Math.min(h - 1, top + (k >> 3)) * w + Math.min(w - 1, left + (k & 7)));
          block[k] = r * (rgb[at] ?? 0) + g * (rgb[at + 1] ?? 0) + bl * (rgb[at + 2] ?? 0) - (i === 0 ? 128 : 0);
        }
        waves(block, mid, out);
        const q = tables[table] ?? [];
        const steps = ZIGZAG.map((z) => Math.round((out[z] ?? 0) / (q[z] ?? 1)));
        const first = steps[0] ?? 0;
        const d = sign(first - (last[i] ?? 0));
        last[i] = first;
        put(dc[d.bits]);
        b.put(d.value, d.bits);
        const end = steps.findLastIndex((n) => n !== 0);
        let zeros = 0;
        for (let k = 1; k <= end; k++) {
          const n = steps[k] ?? 0;
          if (n === 0) {
            zeros++;
            continue;
          }
          for (; zeros > 15; zeros -= 16) put(ac[0xf0]);
          const s = sign(n);
          put(ac[(zeros << 4) | s.bits]);
          b.put(s.value, s.bits);
          zeros = 0;
        }
        if (end < 63) put(ac[0]);
      }
  return b.end();
}
