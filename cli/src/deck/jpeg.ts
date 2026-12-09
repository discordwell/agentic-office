// A JPEG's mean colour over a region, read from each 8 × 8 block's DC coefficient, which is that block's mean, so no
// whole decode is needed (and what is drawn behind words is read from it). Baseline and progressive files with Huffman
// coding, 8-bit samples; grey, YCbCr, RGB, CMYK and YCCK (Adobe). Arithmetic coding, lossless and 12-bit files give
// null. A file's colours go through the ICC profile it carries (icc.ts), where it carries one icc.ts reads.
import { iccProfile, type FromDevice } from "./icc.ts";
import type { MeanColour, Share } from "./ink.ts";

interface Comp {
  readonly id: number;
  readonly h: number;
  readonly v: number;
  readonly tq: number;
  /** Blocks across, padded to whole MCUs: the stride of `means`. */
  readonly wide: number;
  /** Each block's mean, 0 to 255, by row then column. */
  readonly means: Float32Array;
  pred: number;
  /** The DC and AC tables of the scan that reads it. */
  td: number;
  ta: number;
}

interface Huff {
  readonly max: Int32Array;
  readonly ptr: Int32Array;
  readonly min: Int32Array;
  readonly vals: Uint8Array;
}

function huffOf(counts: Uint8Array, vals: Uint8Array): Huff {
  const [max, ptr, min] = [new Int32Array(17).fill(-1), new Int32Array(17), new Int32Array(17)];
  let [code, k] = [0, 0];
  for (let l = 1; l <= 16; l++) {
    const n = counts[l - 1] ?? 0;
    [ptr[l], min[l]] = [k, code];
    code += n;
    k += n;
    max[l] = n > 0 ? code - 1 : -1;
    code <<= 1;
  }
  return { max, ptr, min, vals };
}

/** The entropy-coded bits of a scan, 0xFF00 read as 0xFF. */
class Bits {
  private bit = 0;
  private byte = 0;
  private readonly b: Uint8Array;
  private at: number;
  constructor(b: Uint8Array, at: number) {
    this.b = b;
    this.at = at;
  }
  next(): number {
    if (this.bit === 0) {
      const v = this.b[this.at] ?? 0;
      if (v === 0xff && (this.b[this.at + 1] ?? 0) !== 0)
        throw new RangeError("a marker in a scan");
      this.at += v === 0xff ? 2 : 1;
      [this.byte, this.bit] = [v, 8];
    }
    this.bit--;
    return (this.byte >> this.bit) & 1;
  }
  read(n: number): number {
    let v = 0;
    for (let i = 0; i < n; i++) v = (v << 1) | this.next();
    return v;
  }
  decode(h: Huff | undefined): number {
    if (h === undefined) throw new RangeError("a scan names no such table");
    let code = 0;
    for (let l = 1; l <= 16; l++) {
      code = (code << 1) | this.next();
      if (code <= (h.max[l] ?? -1)) return h.vals[(h.ptr[l] ?? 0) + code - (h.min[l] ?? 0)] ?? 0;
    }
    throw new RangeError("no such Huffman code");
  }
  /** At a restart marker: the bits left in the byte are padding, and the marker is passed. */
  restart(): void {
    this.bit = 0;
    if (this.b[this.at] === 0xff && ((this.b[this.at + 1] ?? 0) & 0xf8) === 0xd0) this.at += 2;
  }
}

const extend = (v: number, s: number): number =>
  s === 0 ? 0 : v < 1 << (s - 1) ? v - (1 << s) + 1 : v;

interface Scan {
  readonly comps: readonly Comp[];
  /** The last coefficient the scan holds: 0 for a DC scan, 63 for a baseline one. */
  readonly se: number;
  /** The successive approximation's low bit of a progressive DC scan. */
  readonly al: number;
  readonly dc: readonly (Huff | undefined)[];
  readonly ac: readonly (Huff | undefined)[];
  readonly q: (c: Comp) => number;
}

/** One block: its DC kept as the block's mean, its AC read past. */
function block(bits: Bits, s: Scan, c: Comp, at: number): void {
  const t = bits.decode(s.dc[c.td]);
  c.pred += extend(bits.read(t), t);
  c.means[at] = Math.min(255, Math.max(0, ((c.pred << s.al) * s.q(c)) / 8 + 128));
  for (let k = 1; s.se > 0 && k < 64;) {
    const rs = bits.decode(s.ac[c.ta]);
    const [r, n] = [rs >> 4, rs & 15];
    if (n === 0 && r !== 15) break;
    k += r + 1;
    bits.read(n);
  }
}

interface Frame {
  readonly w: number;
  readonly h: number;
  readonly hmax: number;
  readonly vmax: number;
}

/** A component's blocks across and down that hold the image, not padded. */
const blocksOf = (f: Frame, c: Comp): [number, number] => [
  Math.ceil(Math.ceil((f.w * c.h) / f.hmax) / 8),
  Math.ceil(Math.ceil((f.h * c.v) / f.vmax) / 8),
];

/** A baseline scan, or a progressive DC scan, read into its components' means from `start`. */
function scan(b: Uint8Array, start: number, s: Scan, f: Frame, restart: number): void {
  const bits = new Bits(b, start);
  for (const c of s.comps) c.pred = 0;
  let n = 0;
  const tick = (): void => {
    n++;
    if (restart === 0 || n % restart !== 0) return;
    bits.restart();
    for (const c of s.comps) c.pred = 0;
  };
  const [one] = s.comps;
  if (s.comps.length === 1 && one !== undefined) {
    const [wide, high] = blocksOf(f, one);
    for (let y = 0; y < high; y++)
      for (let x = 0; x < wide; x++) {
        block(bits, s, one, y * one.wide + x);
        tick();
      }
    return;
  }
  const [mx, my] = [Math.ceil(f.w / (8 * f.hmax)), Math.ceil(f.h / (8 * f.vmax))];
  for (let y = 0; y < my; y++)
    for (let x = 0; x < mx; x++) {
      for (const c of s.comps)
        for (let v = 0; v < c.v; v++)
          for (let h = 0; h < c.h; h++) block(bits, s, c, (y * c.v + v) * c.wide + x * c.h + h);
      tick();
    }
}

const u16 = (b: Uint8Array, at: number): number => ((b[at] ?? 0) << 8) | (b[at + 1] ?? 0);

/** The next marker at or after `at` that is neither a restart nor a stuffed byte. */
function nextMarker(b: Uint8Array, at: number): number {
  for (let i = at; i + 1 < b.length; i++) {
    const m = b[i + 1] ?? 0;
    if (b[i] === 0xff && m !== 0 && m !== 0xff && (m & 0xf8) !== 0xd0) return i;
  }
  return b.length;
}

/** The colour of the components' means, red, green and blue, through `profile` when it has one. */
function rgbOf(
  v: readonly number[],
  transform: number | null,
  profile: FromDevice | null,
): number[] {
  const [a = 0, b = 128, c = 128, k = 255] = v;
  const drawn = (device: readonly number[]): number[] | null =>
    profile === null ? null : profile(device.map((x) => x / 255));
  if (v.length < 3) return drawn([a]) ?? [a, a, a];
  const ycc = [
    a + 1.402 * (c - 128),
    a - 0.344136 * (b - 128) - 0.714136 * (c - 128),
    a + 1.772 * (b - 128),
  ];
  const rgb = transform === 0 ? [a, b, c] : ycc;
  if (v.length === 3) return drawn(rgb) ?? rgb;
  // Adobe's CMYK is stored inverted, each channel 255 less its ink; other CMYK is not. YCCK holds the inks of C, M and
  // Y as a YCbCr colour, as libjpeg's ycck_cmyk_convert reads it, and K inverted.
  const stored = transform === null ? [a, b, c, k] : [a, b, c, k].map((x) => 255 - x);
  const inks = (transform === 2 ? [...ycc, 255 - k] : stored).map((x) => x / 255);
  if (profile !== null) return profile(inks);
  // With no profile, the inks are read as plain RGB: what PowerPoint assumes for such a picture is not known.
  const black = inks[3] ?? 0;
  return inks.slice(0, 3).map((x) => 255 * (1 - x) * (1 - black));
}

const hex = (vs: readonly number[]): string =>
  vs
    .map((v) =>
      Math.round(Math.min(255, Math.max(0, v)))
        .toString(16)
        .padStart(2, "0")
        .toUpperCase(),
    )
    .join("");

function meansOf(
  comps: readonly Comp[],
  f: Frame,
  transform: number | null,
  profile: FromDevice | null,
): MeanColour {
  return (r: Share) => {
    const avg = comps.map((c) => {
      const [cw, ch] = blocksOf(f, c);
      const at = (v: number, n: number): number => Math.min(n, Math.max(0, Math.round(v * n)));
      const [x0, x1, y0, y1] = [at(r.x0, cw), at(r.x1, cw), at(r.y0, ch), at(r.y1, ch)];
      let [sum, n] = [0, 0];
      for (let y = y0; y < Math.max(y1, y0 + 1) && y < ch; y++)
        for (let x = x0; x < Math.max(x1, x0 + 1) && x < cw; x++) {
          sum += c.means[y * c.wide + x] ?? 0;
          n++;
        }
      return n === 0 ? 0 : sum / n;
    });
    return { rgb: hex(rgbOf(avg, transform, profile)), cover: 1 };
  };
}

/** The frame a SOF segment declares, with its components; null for a sample size other than 8 bits. */
function frameOf(
  seg: Uint8Array,
  progressive: boolean,
): { f: Frame; comps: Comp[]; progressive: boolean } | null {
  if (seg[0] !== 8) return null;
  const [h, w, n] = [u16(seg, 1), u16(seg, 3), seg[5] ?? 0];
  const kinds = Array.from({ length: n }, (_, k) => ({
    id: seg[6 + k * 3] ?? 0,
    h: (seg[7 + k * 3] ?? 0x11) >> 4,
    v: (seg[7 + k * 3] ?? 0x11) & 15,
    tq: seg[8 + k * 3] ?? 0,
  }));
  const f: Frame = {
    w,
    h,
    hmax: Math.max(1, ...kinds.map((c) => c.h)),
    vmax: Math.max(1, ...kinds.map((c) => c.v)),
  };
  const [mx, my] = [Math.ceil(w / (8 * f.hmax)), Math.ceil(h / (8 * f.vmax))];
  const comps = kinds.map((c) => ({
    ...c,
    wide: mx * c.h,
    means: new Float32Array(mx * c.h * my * c.v).fill(128),
    pred: 0,
    td: 0,
    ta: 0,
  }));
  return { f, comps, progressive };
}

/** What the segments before a scan declare. */
interface Tables {
  readonly q0: Map<number, number>;
  readonly dc: (Huff | undefined)[];
  readonly ac: (Huff | undefined)[];
  frame: ReturnType<typeof frameOf>;
  restart: number;
  transform: number | null;
  /** The ICC profile's chunks by their sequence number from 1, and how many it has (ICC.1:2010 B.4). */
  readonly icc: Uint8Array[];
  iccCount: number;
}

/** Each quantization table's first value, its DC's step. */
function quantized(t: Tables, seg: Uint8Array): void {
  for (let p = 0; p < seg.length;) {
    const [pq, tq] = [(seg[p] ?? 0) >> 4, (seg[p] ?? 0) & 15];
    t.q0.set(tq, pq === 0 ? (seg[p + 1] ?? 1) : u16(seg, p + 1));
    p += pq === 0 ? 65 : 129;
  }
}

function huffmans(t: Tables, seg: Uint8Array): void {
  for (let p = 0; p < seg.length;) {
    const counts = seg.subarray(p + 1, p + 17);
    const total = counts.reduce((s, x) => s + x, 0);
    const kind = (seg[p] ?? 0) >> 4 === 0 ? t.dc : t.ac;
    kind[(seg[p] ?? 0) & 15] = huffOf(counts, seg.slice(p + 17, p + 17 + total));
    p += 17 + total;
  }
}

/** A scan's header and its data from `start`: read when it holds each block's mean, passed by otherwise. */
function scanned(t: Tables, b: Uint8Array, seg: Uint8Array, start: number): void {
  const frame = t.frame;
  if (frame === null) throw new RangeError("a scan before its frame");
  const n = seg[0] ?? 0;
  const comps = Array.from({ length: n }, (_, k) => {
    const c = frame.comps.find((x) => x.id === seg[1 + k * 2]);
    if (c === undefined) throw new RangeError("a scan names no component");
    [c.td, c.ta] = [(seg[2 + k * 2] ?? 0) >> 4, (seg[2 + k * 2] ?? 0) & 15];
    return c;
  });
  const [ss, se, ahal] = [seg[1 + n * 2] ?? 0, seg[2 + n * 2] ?? 63, seg[3 + n * 2] ?? 0];
  // A progressive file's first DC scan holds each block's mean; its other scans only refine it.
  if (frame.progressive && (ss !== 0 || ahal >> 4 !== 0)) return;
  const q = (c: Comp): number => t.q0.get(c.tq) ?? 1;
  const s: Scan = frame.progressive
    ? { comps, se: 0, al: ahal & 15, dc: t.dc, ac: t.ac, q }
    : { comps, se, al: 0, dc: t.dc, ac: t.ac, q };
  scan(b, start, s, frame.f, t.restart);
}

/** One segment before a scan into the tables; false for a coding this does not read. */
function segment(t: Tables, m: number, seg: Uint8Array): boolean {
  if (m === 0xdb) quantized(t, seg);
  else if (m === 0xc4) huffmans(t, seg);
  else if (m === 0xc0 || m === 0xc1 || m === 0xc2) t.frame = frameOf(seg, m === 0xc2);
  else if (m >= 0xc3 && m <= 0xcf && m !== 0xc8 && m !== 0xcc) return false;
  else if (m === 0xdd) t.restart = u16(seg, 0);
  else if (m === 0xee && String.fromCharCode(...seg.subarray(0, 5)) === "Adobe")
    t.transform = seg[11] ?? 0;
  else if (m === 0xe2 && String.fromCharCode(...seg.subarray(0, 12)) === "ICC_PROFILE\0") {
    t.icc[seg[12] ?? 0] = seg.subarray(14);
    t.iccCount = seg[13] ?? 0;
  }
  return true;
}

/** The profile its chunks hold, for `channels` components, or null when it has none or one is missing. */
function profileOf(t: Tables, channels: number): FromDevice | null {
  const parts: Uint8Array[] = [];
  for (let k = 1; k <= t.iccCount; k++) {
    const part = t.icc[k];
    if (part === undefined) return null;
    parts.push(part);
  }
  if (parts.length === 0) return null;
  const all = new Uint8Array(parts.reduce((n, x) => n + x.length, 0));
  let at = 0;
  for (const x of parts) {
    all.set(x, at);
    at += x.length;
  }
  return iccProfile(all, channels);
}

/** A JPEG read once for its mean colours over regions; null for one this cannot read. */
export function jpegMeans(b: Uint8Array): MeanColour | null {
  if (b[0] !== 0xff || b[1] !== 0xd8) return null;
  const t: Tables = {
    q0: new Map(),
    dc: [],
    ac: [],
    frame: null,
    restart: 0,
    transform: null,
    icc: [],
    iccCount: 0,
  };
  try {
    for (let i = 2; i + 4 <= b.length && b[i] === 0xff && b[i + 1] !== 0xd9;) {
      const m = b[i + 1] ?? 0;
      const len = u16(b, i + 2);
      const seg = b.subarray(i + 4, i + 2 + len);
      if (m === 0xda) {
        scanned(t, b, seg, i + 2 + len);
        i = nextMarker(b, i + 2 + len);
      } else if (!segment(t, m, seg)) return null;
      else i += 2 + len;
    }
  } catch {
    return null;
  }
  if (t.frame === null) return null;
  const profile = profileOf(t, t.frame.comps.length);
  return meansOf(t.frame.comps, t.frame.f, t.transform, profile);
}
