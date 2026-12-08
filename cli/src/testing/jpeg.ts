// A JPEG of one colour for the deck folder's tests: baseline, 8-bit, each component sampled 1 × 1, every
// quantization step 1, so each block's DC is 8 × (its value - 128) and every AC is zero. Grey is Y with Cb and Cr
// 128; Adobe's YCCK (transform 2) holds 255 less each ink-inverted CMY as YCbCr, then K. A CMYK file may carry an
// ICC profile in APP2 chunks, as Photoshop writes one.

class BitWriter {
  private readonly out: number[] = [];
  private byte = 0;
  private bits = 0;
  put(value: number, n: number): void {
    for (let i = n - 1; i >= 0; i--) {
      this.byte = (this.byte << 1) | ((value >> i) & 1);
      if (++this.bits === 8) this.flush();
    }
  }
  private flush(): void {
    this.out.push(this.byte);
    if (this.byte === 0xff) this.out.push(0);
    [this.byte, this.bits] = [0, 0];
  }
  done(): number[] {
    if (this.bits > 0) this.put((1 << (8 - this.bits)) - 1, 8 - this.bits);
    return this.out;
  }
}

const seg = (marker: number, body: readonly number[]): number[] => [
  0xff,
  marker,
  (body.length + 2) >> 8,
  (body.length + 2) & 255,
  ...body,
];

/** The YCbCr of an RGB colour, as JPEG's encoders convert it. */
export const yccOf = (r: number, g: number, b: number): [number, number, number] => [
  Math.round(0.299 * r + 0.587 * g + 0.114 * b),
  Math.round(128 - 0.168736 * r - 0.331264 * g + 0.5 * b),
  Math.round(128 + 0.5 * r - 0.418688 * g - 0.081312 * b),
];

/** The profile's APP2 segments, each at most 65,519 bytes of it after its 14-byte head (ICC.1:2010 B.4). */
function iccSegments(icc: Uint8Array): number[] {
  const size = 65_519;
  const count = Math.ceil(icc.length / size);
  const head = [..."ICC_PROFILE"].map((c) => c.charCodeAt(0));
  return Array.from({ length: count }, (_, k) =>
    seg(0xe2, [...head, 0, k + 1, count, ...icc.subarray(k * size, (k + 1) * size)]),
  ).flat();
}

/**
 * A `w` × `h` JPEG whose every pixel holds `comps` (three or four component values), with Adobe's marker and its
 * colour transform when `adobe` is not null, and `icc` as its ICC profile.
 */
export function solidJpeg(
  w: number,
  h: number,
  comps: readonly number[],
  adobe: number | null = null,
  icc: Uint8Array | null = null,
): Uint8Array {
  const bits = new BitWriter();
  const preds = comps.map(() => 0);
  for (let b = 0; b < Math.ceil(w / 8) * Math.ceil(h / 8); b++)
    comps.forEach((v, k) => {
      const dc = 8 * (v - 128);
      const diff = dc - (preds[k] ?? 0);
      preds[k] = dc;
      const s = diff === 0 ? 0 : Math.floor(Math.log2(Math.abs(diff))) + 1;
      // The DC table holds categories 0 to 11, each a 4-bit code equal to it; the AC table holds only EOB, as "0".
      bits.put(s, 4);
      if (s > 0) bits.put(diff < 0 ? diff + (1 << s) - 1 : diff, s);
      bits.put(0, 1);
    });
  const n = comps.length;
  const ids = comps.map((_, k) => k + 1);
  return new Uint8Array([
    0xff,
    0xd8,
    ...(icc === null ? [] : iccSegments(icc)),
    ...(adobe === null ? [] : seg(0xee, [65, 100, 111, 98, 101, 0, 100, 0, 0, 0, 0, adobe])),
    ...seg(0xdb, [0, ...Array.from({ length: 64 }, () => 1)]),
    ...seg(0xc0, [8, h >> 8, h & 255, w >> 8, w & 255, n, ...ids.flatMap((id) => [id, 0x11, 0])]),
    ...seg(0xc4, [
      0x00,
      ...Array.from({ length: 16 }, (_, i) => (i === 3 ? 12 : 0)),
      ...Array.from({ length: 12 }, (_, i) => i),
    ]),
    ...seg(0xc4, [0x10, ...Array.from({ length: 16 }, (_, i) => (i === 0 ? 1 : 0)), 0x00]),
    ...seg(0xda, [n, ...ids.flatMap((id) => [id, 0x00]), 0, 63, 0]),
    ...bits.done(),
    0xff,
    0xd9,
  ]);
}

/**
 * A version 2 CMYK printer profile whose A2B0 is a lut8 (ICC.1:2010 10.8) of a two-point grid that gives every ink
 * the one Lab colour `lab`, its input and output tables passing values through.
 */
export function flatCmykProfile(lab: readonly [number, number, number]): Uint8Array {
  const ascii = (t: string): number[] => [...t].map((c) => c.charCodeAt(0));
  const u32 = (v: number): number[] => [v >>> 24, (v >>> 16) & 255, (v >>> 8) & 255, v & 255];
  const [l, a, b] = lab;
  const node = [Math.round((l / 100) * 255), Math.round(a + 128), Math.round(b + 128)];
  const ramp = Array.from({ length: 256 }, (_, k) => k);
  const one = u32(0x0001_0000);
  const matrix = [one, u32(0), u32(0), u32(0), one, u32(0), u32(0), u32(0), one].flat();
  const lut = [
    ...ascii("mft1"),
    0,
    0,
    0,
    0,
    4,
    3,
    2,
    0,
    ...matrix,
    ...Array.from({ length: 4 }, () => ramp).flat(),
    ...Array.from({ length: 16 }, () => node).flat(),
    ...Array.from({ length: 3 }, () => ramp).flat(),
  ];
  const at = 128 + 4 + 12;
  const size = at + lut.length;
  const header = [
    ...u32(size),
    ...ascii("none"),
    2,
    0x10,
    0,
    0,
    ...ascii("prtrCMYKLab "),
    ...Array.from({ length: 12 }, () => 0),
    ...ascii("acsp"),
    ...Array.from({ length: 88 }, () => 0),
  ];
  return new Uint8Array([
    ...header,
    ...u32(1),
    ...ascii("A2B0"),
    ...u32(at),
    ...u32(lut.length),
    ...lut,
  ]);
}
