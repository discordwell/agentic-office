// A picture's colours through the ICC profile it carries, as a colour-managed viewer draws them; its values read as
// sRGB come out other colours (PowerPoint drew a CMYK JPEG's 100% cyan and 55% yellow teal, through its press
// profile, where the inks read as plain RGB give 00FF73). Reads the profile's A2B0 table (ICC.1:2010's lut8, lut16 or
// lutAtoB type) to Lab or XYZ, else an RGB profile's matrix and curves or a grey profile's curve, then D50 to sRGB.
// Any other profile gives null, and the caller reads the picture without one.

/** A colour, each component 0 to 1 in the profile's colour space (a CMYK one's inks), as sRGB 0 to 255. */
export type FromDevice = (values: readonly number[]) => number[];

type Curve = (v: number) => number;
type Stage = (v: readonly number[]) => number[];

const tag = (b: Uint8Array, at: number): string => String.fromCharCode(...b.subarray(at, at + 4));
const u16 = (b: Uint8Array, at: number): number => ((b[at] ?? 0) << 8) | (b[at + 1] ?? 0);
const u32 = (b: Uint8Array, at: number): number => u16(b, at) * 65_536 + u16(b, at + 2);
/** An s15Fixed16Number. */
const s15 = (b: Uint8Array, at: number): number => (u32(b, at) | 0) / 65_536;
/** 0 to 1, and 0 for NaN. */
const unit = (v: number): number => (v > 0 ? (v < 1 ? v : 1) : 0);

/** `n` values from `at`, each `size` bytes wide, as 0 to 1. */
function values(b: Uint8Array, at: number, n: number, size: 1 | 2): Float64Array {
  const out = new Float64Array(n);
  for (let k = 0; k < n; k++)
    out[k] = size === 1 ? (b[at + k] ?? 0) / 255 : u16(b, at + 2 * k) / 65_535;
  return out;
}

/** A one-dimensional table at `v`, 0 to 1, between its entries. */
function table(t: Float64Array, v: number): number {
  const x = unit(v) * (t.length - 1);
  const k = Math.min(t.length - 2, Math.floor(x));
  return (t[k] ?? 0) + ((t[k + 1] ?? 0) - (t[k] ?? 0)) * (x - k);
}

const pow = (v: number, g: number): number => (v > 0 ? v ** g : 0);

/** A parametric curve of function type 0 to 4, from its parameters g, a, b, c, d, e and f. */
function parametric(type: number, p: readonly number[]): Curve {
  const [g = 1, a = 1, b = 0, c = 0, d = 0, e = 0, f = 0] = p;
  if (type === 0) return (x) => pow(x, g);
  if (type === 1) return (x) => (a * x + b >= 0 ? pow(a * x + b, g) : 0);
  if (type === 2) return (x) => (a * x + b >= 0 ? pow(a * x + b, g) + c : c);
  if (type === 3) return (x) => (x >= d ? pow(a * x + b, g) : c * x);
  return (x) => (x >= d ? pow(a * x + b, g) + e : c * x + f);
}

/** The curve or parametric curve at `at`, with the bytes it takes; null for any other type, or one cut short. */
function curveAt(b: Uint8Array, at: number): { f: Curve; size: number } | null {
  const kind = tag(b, at);
  if (kind === "curv") {
    const n = u32(b, at + 8);
    if (at + 12 + 2 * n > b.length) return null;
    const size = 12 + 2 * n;
    if (n === 0) return { f: (x) => x, size };
    if (n === 1) return { f: parametric(0, [u16(b, at + 12) / 256]), size };
    const t = values(b, at + 12, n, 2);
    return { f: (x) => table(t, x), size };
  }
  const count = [1, 3, 4, 5, 7][u16(b, at + 8)];
  if (kind !== "para" || count === undefined || at + 12 + 4 * count > b.length) return null;
  const p = Array.from({ length: count }, (_, k) => s15(b, at + 12 + 4 * k));
  return { f: parametric(u16(b, at + 8), p), size: 12 + 4 * count };
}

/** `n` curves one after another from `at`, each starting on a 4-byte boundary, as a stage. */
function curvesAt(b: Uint8Array, at: number, n: number): Stage | null {
  const fs: Curve[] = [];
  for (let k = 0, p = at; k < n; k++) {
    const c = curveAt(b, p);
    if (c === null) return null;
    fs.push(c.f);
    p += Math.ceil(c.size / 4) * 4;
  }
  return (v) => v.map((x, i) => unit((fs[i] ?? unit)(unit(x))));
}

/** A grid's outputs at `v`, interpolated between its 2^n nearest nodes; the first input varies slowest. */
function grid(grids: readonly number[], outs: number, nodes: Float64Array): Stage {
  return (v) => {
    const at = v.map((x, i) => unit(x) * ((grids[i] ?? 2) - 1));
    const base = at.map((x, i) => Math.min((grids[i] ?? 2) - 2, Math.floor(x)));
    const out = new Array<number>(outs).fill(0);
    for (let corner = 0; corner < 1 << v.length; corner++) {
      let [w, cell] = [1, 0];
      for (let i = 0; i < v.length; i++) {
        const up = (corner >> (v.length - 1 - i)) & 1;
        const f = (at[i] ?? 0) - (base[i] ?? 0);
        w *= up === 1 ? f : 1 - f;
        cell = cell * (grids[i] ?? 2) + (base[i] ?? 0) + up;
      }
      for (let o = 0; o < outs; o++) out[o] = (out[o] ?? 0) + w * (nodes[cell * outs + o] ?? 0);
    }
    return out;
  };
}

/** A grid of `ins` inputs and `outs` outputs at `at`, its node values `size` bytes wide; null when cut short. */
function gridAt(
  b: Uint8Array,
  at: number,
  grids: readonly number[],
  outs: number,
  size: 1 | 2,
): Stage | null {
  const cells = grids.reduce((n, g) => n * g, outs);
  if (grids.some((g) => g < 2) || at + cells * size > b.length) return null;
  return grid(grids, outs, values(b, at, cells, size));
}

/** The PCS a table's outputs encode, as D50 XYZ. */
type Pcs = "lab" | "lab16" | "xyz";

/** A lut8 or lut16 of `ins` inputs and 3 outputs at `at`: input tables, grid, output tables. */
function lutAt(b: Uint8Array, at: number, ins: number): Stage[] | null {
  const size = tag(b, at) === "mft1" ? 1 : 2;
  const [n, m] = size === 1 ? [256, 256] : [u16(b, at + 48), u16(b, at + 50)];
  const [grids, p] = [
    Array.from({ length: ins }, () => b[at + 10] ?? 0),
    at + (size === 1 ? 48 : 52),
  ];
  if (b[at + 8] !== ins || b[at + 9] !== 3 || n < 2 || m < 2) return null;
  const tables = (from: number, count: number, entries: number): Stage | null => {
    if (from + count * entries * size > b.length) return null;
    const ts = Array.from({ length: count }, (_, k) =>
      values(b, from + k * entries * size, entries, size),
    );
    return (v) => v.map((x, i) => table(ts[i] ?? new Float64Array([0, 1]), x));
  };
  const cells = grids.reduce((c, g) => c * g, 3);
  const input = tables(p, ins, n);
  const lut = gridAt(b, p + ins * n * size, grids, 3, size);
  const output = tables(p + (ins * n + cells) * size, 3, m);
  return input === null || lut === null || output === null ? null : [input, lut, output];
}

/** A lutAtoB of `ins` inputs and 3 outputs at `at`: A curves, grid, M curves, matrix, B curves, each but B optional. */
function lutAtoBAt(b: Uint8Array, at: number, ins: number): Stage[] | null {
  if (b[at + 8] !== ins || b[at + 9] !== 3) return null;
  const [bAt = 0, matrixAt = 0, mAt = 0, gridFrom = 0, aAt = 0] = [12, 16, 20, 24, 28].map((k) =>
    u32(b, at + k),
  );
  const stages: (Stage | null)[] = [];
  if (aAt !== 0) stages.push(curvesAt(b, at + aAt, ins));
  if (gridFrom !== 0) {
    const g = at + gridFrom;
    const size = b[g + 16];
    const grids = Array.from({ length: ins }, (_, i) => b[g + i] ?? 0);
    stages.push(size === 1 || size === 2 ? gridAt(b, g + 20, grids, 3, size) : null);
  } else if (ins !== 3) return null;
  if (mAt !== 0) stages.push(curvesAt(b, at + mAt, 3));
  if (matrixAt !== 0 && at + matrixAt + 48 <= b.length) {
    const e = Array.from({ length: 12 }, (_, k) => s15(b, at + matrixAt + 4 * k));
    stages.push((v) =>
      [0, 1, 2].map((r) =>
        [0, 1, 2].reduce((s, c) => s + (e[3 * r + c] ?? 0) * (v[c] ?? 0), e[9 + r] ?? 0),
      ),
    );
  } else if (matrixAt !== 0) return null;
  stages.push(bAt === 0 ? null : curvesAt(b, at + bAt, 3));
  return stages.every((s) => s !== null) ? stages : null;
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

/**
 * A table's outputs, 0 to 1, as XYZ. A lut16's Lab is the version 2 encoding (L 100 at FF00, ICC.1:2010 A.2); a
 * lut8's and a lutAtoB's L 100 at the top of the range; an XYZ value 1 at 8000.
 */
function decoded(pcs: Pcs, [x = 0, y = 0, z = 0]: readonly number[]): number[] {
  if (pcs === "xyz") return [x, y, z].map((v) => (v * 65_535) / 32_768);
  if (pcs === "lab") return labToXyz(x * 100, y * 255 - 128, z * 255 - 128);
  return labToXyz((x * 65_535 * 100) / 65_280, (y * 65_535) / 256 - 128, (z * 65_535) / 256 - 128);
}

function xyzToSrgb(xyz: readonly number[]): number[] {
  return TO_SRGB.map((row) => {
    const v = row.reduce((s, c, i) => s + c * (xyz[i] ?? 0), 0);
    const e = v <= 0.0031308 ? 12.92 * v : 1.055 * Math.max(v, 0) ** (1 / 2.4) - 0.055;
    return 255 * unit(e);
  });
}

const CHANNELS: Readonly<Record<string, number>> = { GRAY: 1, "RGB ": 3, CMYK: 4 };

/** The profile's A2B0 table as XYZ; null when it has none this reads. */
function tableOf(b: Uint8Array, at: number | undefined, ins: number, pcs: string): Stage | null {
  if (at === undefined) return null;
  const kind = tag(b, at);
  const stages =
    kind === "mAB "
      ? lutAtoBAt(b, at, ins)
      : kind === "mft1" || kind === "mft2"
        ? lutAt(b, at, ins)
        : null;
  // A lut8 has no XYZ encoding.
  const enc: Pcs | null =
    pcs === "XYZ " ? (kind === "mft1" ? null : "xyz") : kind === "mft2" ? "lab16" : "lab";
  if (stages === null || enc === null) return null;
  return (v) =>
    decoded(
      enc,
      stages.reduce((x, s) => s(x), v),
    );
}

/** An RGB profile's matrix and curves, or a grey profile's curve, as XYZ; null when it has not all of them. */
function shaperOf(
  b: Uint8Array,
  tags: ReadonlyMap<string, number>,
  ins: number,
  pcs: string,
): Stage | null {
  const curve = (t: string): Curve | null => {
    const at = tags.get(t);
    return at === undefined ? null : (curveAt(b, at)?.f ?? null);
  };
  if (ins === 1) {
    const trc = curve("kTRC");
    if (trc === null) return null;
    return pcs === "Lab "
      ? (v) => labToXyz(unit(trc(v[0] ?? 0)) * 100, 0, 0)
      : (v) => D50.map((w) => w * unit(trc(v[0] ?? 0)));
  }
  const trcs = ["rTRC", "gTRC", "bTRC"].map(curve);
  const cols = ["rXYZ", "gXYZ", "bXYZ"].map((t) => {
    const at = tags.get(t);
    return at === undefined || tag(b, at) !== "XYZ " || at + 20 > b.length
      ? null
      : [0, 1, 2].map((k) => s15(b, at + 8 + 4 * k));
  });
  if (ins !== 3 || pcs !== "XYZ " || trcs.some((c) => c === null) || cols.some((c) => c === null))
    return null;
  return (v) => {
    const lin = v.map((x, i) => unit(trcs[i]?.(x) ?? 0));
    return [0, 1, 2].map((r) => cols.reduce((s, c, k) => s + (c?.[r] ?? 0) * (lin[k] ?? 0), 0));
  };
}

/**
 * The profile's colours, from `channels` components, as sRGB; null for a profile of another colour space, or one
 * whose A2B0 table, matrix and curves, or grey curve this does not read.
 */
export function iccProfile(b: Uint8Array, channels: number): FromDevice | null {
  if (b.length < 132 || CHANNELS[tag(b, 16)] !== channels) return null;
  const pcs = tag(b, 20);
  if (pcs !== "Lab " && pcs !== "XYZ ") return null;
  const count = Math.min(u32(b, 128), Math.floor((b.length - 132) / 12));
  const tags = new Map<string, number>();
  for (let k = 0; k < count; k++) tags.set(tag(b, 132 + 12 * k), u32(b, 136 + 12 * k));
  const toXyz = tableOf(b, tags.get("A2B0"), channels, pcs) ?? shaperOf(b, tags, channels, pcs);
  return toXyz === null ? null : (v) => xyzToSrgb(toXyz(v.map(unit)));
}
