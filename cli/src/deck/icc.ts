// A CMYK picture's colours through the ICC profile it carries, as a colour-managed viewer draws them: PowerPoint draws
// a CMYK JPEG through its own profile, and ink values read as plain RGB come out brighter (100% cyan and 55% yellow:
// 00FF73 read naively, teal through a press profile). Reads the profile's A2B0 table when it is a lut8 or lut16 (every
// version 2 profile; ICC.1:2010 10.8 and 10.9) to Lab or XYZ, then D50 to sRGB. A lutAtoB table (some version 4
// profiles) gives null, and the caller reads the inks naively.

/** A CMYK colour, each ink 0 to 1, as sRGB 0 to 255. */
export type FromInks = (inks: readonly number[]) => number[];

interface Lut {
  readonly ins: number;
  readonly outs: number;
  readonly grid: number;
  /** Each table's entries, 0 to 1. */
  readonly input: readonly Float64Array[];
  readonly clut: Float64Array;
  readonly output: readonly Float64Array[];
}

const tag = (b: Uint8Array, at: number): string => String.fromCharCode(...b.subarray(at, at + 4));
const u16 = (b: Uint8Array, at: number): number => ((b[at] ?? 0) << 8) | (b[at + 1] ?? 0);
const u32 = (b: Uint8Array, at: number): number => u16(b, at) * 65_536 + u16(b, at + 2);

/** `n` values from `at`, each `size` bytes wide, as 0 to 1. */
function values(b: Uint8Array, at: number, n: number, size: 1 | 2): Float64Array {
  const out = new Float64Array(n);
  for (let k = 0; k < n; k++)
    out[k] = size === 1 ? (b[at + k] ?? 0) / 255 : u16(b, at + 2 * k) / 65_535;
  return out;
}

/** A table that passes its value through, for an index past the tables a lut holds. */
const SAME = new Float64Array([0, 1]);

/** A lut8 (mft1) or lut16 (mft2) table of 4 inputs and 3 outputs at `at`; null for any other, or one cut short. */
function lutAt(b: Uint8Array, at: number): Lut | null {
  const kind = tag(b, at);
  if (kind !== "mft1" && kind !== "mft2") return null;
  const [ins, outs, grid] = [b[at + 8] ?? 0, b[at + 9] ?? 0, b[at + 10] ?? 0];
  if (ins !== 4 || outs !== 3 || grid < 2) return null;
  const size = kind === "mft1" ? 1 : 2;
  const [n, m] = size === 1 ? [256, 256] : [u16(b, at + 48), u16(b, at + 50)];
  const cells = grid ** ins * outs;
  let p = at + (size === 1 ? 48 : 52);
  if (n < 2 || m < 2 || p + (ins * n + cells + outs * m) * size > b.length) return null;
  const input = Array.from({ length: ins }, (_, k) => values(b, p + k * n * size, n, size));
  p += ins * n * size;
  const clut = values(b, p, cells, size);
  p += cells * size;
  const output = Array.from({ length: outs }, (_, k) => values(b, p + k * m * size, m, size));
  return { ins, outs, grid, input, clut, output };
}

/** A one-dimensional table at `v`, 0 to 1, between its entries. */
function curve(t: Float64Array, v: number): number {
  const x = Math.min(1, Math.max(0, v)) * (t.length - 1);
  const k = Math.min(t.length - 2, Math.floor(x));
  return (t[k] ?? 0) + ((t[k + 1] ?? 0) - (t[k] ?? 0)) * (x - k);
}

/** The table's outputs at `inks`, the grid interpolated between its 16 nearest nodes; the first input varies slowest. */
function evaluate(l: Lut, inks: readonly number[]): number[] {
  const at = inks.map((v, i) => curve(l.input[i] ?? SAME, v) * (l.grid - 1));
  const base = at.map((x) => Math.min(l.grid - 2, Math.floor(x)));
  const out = new Array<number>(l.outs).fill(0);
  for (let corner = 0; corner < 1 << l.ins; corner++) {
    let [w, cell] = [1, 0];
    for (let i = 0; i < l.ins; i++) {
      const up = (corner >> (l.ins - 1 - i)) & 1;
      const f = (at[i] ?? 0) - (base[i] ?? 0);
      w *= up === 1 ? f : 1 - f;
      cell = cell * l.grid + (base[i] ?? 0) + up;
    }
    const first = cell * l.outs;
    for (let o = 0; o < l.outs; o++) out[o] = (out[o] ?? 0) + w * (l.clut[first + o] ?? 0);
  }
  return out.map((v, o) => curve(l.output[o] ?? SAME, v));
}

/** D50 white, and XYZ under it to linear sRGB with Bradford's adaptation to D65. */
const D50 = [0.9642, 1, 0.8249];
const TO_SRGB = [
  [3.1338561, -1.6168667, -0.4906146],
  [-0.9787684, 1.9161415, 0.033454],
  [0.0719453, -0.2289914, 1.4052427],
];

function labToXyz(l: number, a: number, bb: number): number[] {
  const fy = (l + 16) / 116;
  const f = [fy + a / 500, fy, fy - bb / 200];
  return f.map((v, i) => (D50[i] ?? 1) * (v > 6 / 29 ? v ** 3 : 3 * (6 / 29) ** 2 * (v - 4 / 29)));
}

function xyzToSrgb(xyz: readonly number[]): number[] {
  return TO_SRGB.map((row) => {
    const v = row.reduce((s, c, i) => s + c * (xyz[i] ?? 0), 0);
    const e = v <= 0.0031308 ? 12.92 * v : 1.055 * Math.max(v, 0) ** (1 / 2.4) - 0.055;
    return Math.min(255, Math.max(0, e * 255));
  });
}

/**
 * The profile's CMYK to sRGB, or null for a profile that is not CMYK to Lab or XYZ through a lut8 or lut16 A2B0. A
 * lut16's Lab is the version 2 encoding (L 100 at FF00, ICC.1:2010 A.2), a lut8's L 100 at FF.
 */
export function cmykProfile(b: Uint8Array): FromInks | null {
  if (b.length < 132 || tag(b, 16) !== "CMYK") return null;
  const pcs = tag(b, 20);
  const count = Math.min(u32(b, 128), Math.floor((b.length - 132) / 12));
  const entry = Array.from({ length: count }, (_, k) => 132 + 12 * k).find(
    (at) => tag(b, at) === "A2B0",
  );
  if (entry === undefined) return null;
  const start = u32(b, entry + 4);
  const wide = tag(b, start) === "mft2";
  const lut = lutAt(b, start);
  // A lut8 has no XYZ encoding.
  if (lut === null || !(pcs === "Lab " || (pcs === "XYZ " && wide))) return null;
  return (inks) => {
    const [x = 0, y = 0, z = 0] = evaluate(lut, inks);
    if (pcs === "XYZ ") return xyzToSrgb([x, y, z].map((v) => (v * 65_535) / 32_768));
    const lightness = wide ? (x * 65_535 * 100) / 65_280 : x * 100;
    const scale = wide ? 65_535 / 256 : 255;
    return xyzToSrgb(labToXyz(lightness, y * scale - 128, z * scale - 128));
  };
}
