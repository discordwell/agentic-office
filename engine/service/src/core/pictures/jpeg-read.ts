// The samples of a JPEG, each colour component as a plane of its own at the file's own sizes, before any colours are
// made of them (ITU-T T.81): baseline, extended and progressive files, Huffman coded, of 8 bits a sample. Samples are in
// sixteenths of a level about the middle grey, so that blocks written again on the same grid come out as they were.
import { segmentsOf, type Segment } from "../pdf/pictures/jpeg.ts";
import { inverse, NATURAL } from "./dct.ts";

/** One component's samples, row by row. */
export interface Plane {
  readonly id: number;
  /** How many blocks of it stand across and down in one unit of the file. */
  readonly h: number;
  readonly v: number;
  readonly w: number;
  readonly rows: number;
  /** Its quantization table, in reading order. */
  readonly quant: Uint16Array;
  readonly samples: Int16Array;
}

export interface Samples {
  readonly w: number;
  readonly h: number;
  readonly planes: readonly Plane[];
}

interface Comp {
  readonly id: number;
  readonly h: number;
  readonly v: number;
  readonly tq: number;
  /** Blocks across and down that hold samples of the picture. */
  readonly wide: number;
  readonly high: number;
  /** Blocks from one row to the next, padded to whole units. */
  readonly stride: number;
  readonly coefs: Int16Array;
  quant: Uint16Array | null;
}

interface Frame {
  readonly w: number;
  readonly h: number;
  readonly progressive: boolean;
  readonly comps: readonly Comp[];
  readonly across: number;
  readonly down: number;
}

/** A Huffman table by the next sixteen bits: the code's length above, its symbol below. */
type Table = Uint16Array;

const u16 = (b: Uint8Array, at: number): number => ((b[at] ?? 0) << 8) | (b[at + 1] ?? 0);

function tableOf(counts: Uint8Array, symbols: Uint8Array): Table {
  const out = new Uint16Array(65_536);
  let [code, k] = [0, 0];
  for (let l = 1; l <= 16; l++) {
    for (let n = counts[l - 1] ?? 0; n > 0; n--) {
      const from = code << (16 - l);
      out.fill((l << 8) | (symbols[k++] ?? 0), from, from + (1 << (16 - l)));
      code++;
    }
    code <<= 1;
  }
  return out;
}

/** The bits of a scan's coded data, noughts after its end. */
class Bits {
  private held = 0;
  private n = 0;
  private at: number;
  private readonly b: Uint8Array;
  constructor(b: Uint8Array, at: number) {
    this.b = b;
    this.at = at;
  }
  private fill(): void {
    while (this.n <= 24) {
      const v = this.b[this.at] ?? 0xff;
      const marker = v === 0xff && this.b[this.at + 1] !== 0;
      this.held = (this.held << 8) | (marker ? 0 : v);
      this.n += 8;
      if (!marker) this.at += v === 0xff ? 2 : 1;
    }
  }
  read(k: number): number {
    if (k === 0) return 0;
    if (this.n < k) this.fill();
    this.n -= k;
    return (this.held >>> this.n) & ((1 << k) - 1);
  }
  symbol(t: Table | undefined): number {
    if (this.n < 16) this.fill();
    const hit = t?.[(this.held >>> (this.n - 16)) & 0xffff] ?? 0;
    if (hit === 0) throw new RangeError("no such code in a JPEG's scan");
    this.n -= hit >> 8;
    return hit & 0xff;
  }
  /** A number of `s` bits, its first bit telling its sign. */
  signed(s: number): number {
    const v = this.read(s);
    return s === 0 || v >= 1 << (s - 1) ? v : v - (1 << s) + 1;
  }
  restart(): void {
    [this.held, this.n] = [0, 0];
    if (this.b[this.at] === 0xff && ((this.b[this.at + 1] ?? 0) & 0xf8) === 0xd0) this.at += 2;
  }
}

/** What one scan codes: of each block the coefficients `from` to `to`, down to the bit `low`, `high` the bit before it. */
interface Scan {
  readonly bits: Bits;
  readonly dc: readonly (Table | undefined)[];
  readonly ac: readonly (Table | undefined)[];
  readonly from: number;
  readonly to: number;
  readonly high: number;
  readonly low: number;
  readonly progressive: boolean;
  /** Blocks yet to come whose further coefficients in this scan are all nought. */
  empty: number;
}

/** A first pass over a block: its mean's step from the block before, then its other coefficients. Returns the mean. */
function first(s: Scan, c: Int16Array, at: number, dc: Table | undefined, ac: Table | undefined, before: number): number {
  let mean = before;
  let k = s.from;
  if (k === 0) {
    mean += s.bits.signed(s.bits.symbol(dc));
    c[at] = mean << s.low;
    k = 1;
  }
  if (s.empty > 0) {
    s.empty--;
    return mean;
  }
  while (k <= s.to) {
    const rs = s.bits.symbol(ac);
    const [run, size] = [rs >> 4, rs & 15];
    if (size === 0 && run < 15) {
      if (s.progressive) s.empty = (1 << run) - 1 + s.bits.read(run);
      break;
    }
    k += run;
    if (size > 0) c[at + (NATURAL[k] ?? 0)] = s.bits.signed(size) << s.low;
    k++;
  }
  return mean;
}

/** One bit more of a coefficient that is not nought. */
function refined(s: Scan, c: Int16Array, at: number): void {
  const [v, bit] = [c[at] ?? 0, 1 << s.low];
  if (s.bits.read(1) === 1 && (Math.abs(v) & bit) === 0) c[at] = v + (v > 0 ? bit : -bit);
}

/** A later pass over a block's coefficients past the mean (T.81, G.1.2.3): a bit more of each there is, and new ones of one bit. */
function further(s: Scan, c: Int16Array, at: number, ac: Table | undefined): void {
  let k = s.from;
  while (s.empty === 0 && k <= s.to) {
    const rs = s.bits.symbol(ac);
    let run = rs >> 4;
    const size = rs & 15;
    if (size === 0 && run < 15) {
      s.empty = (1 << run) + s.bits.read(run);
      break;
    }
    const fresh = size === 0 ? 0 : s.bits.read(1) === 1 ? 1 << s.low : -(1 << s.low);
    for (; k <= s.to; k++) {
      const z = at + (NATURAL[k] ?? 0);
      if (c[z] !== 0) refined(s, c, z);
      else if (run-- === 0) {
        if (fresh !== 0) c[z] = fresh;
        break;
      }
    }
    k++;
  }
  if (s.empty === 0) return;
  for (; k <= s.to; k++) {
    const z = at + (NATURAL[k] ?? 0);
    if (c[z] !== 0) refined(s, c, z);
  }
  s.empty--;
}

/** Pixels: a small file may claim 65,535 each way. */
const MOST = 210_000_000;

function frameOf(s: Segment): Frame {
  const { body, marker } = s;
  if (marker > 0xc2 || body[0] !== 8) throw new RangeError("a JPEG of another coding");
  const [h, w, n] = [u16(body, 1), u16(body, 3), body[5] ?? 0];
  if (w * h > MOST) throw new RangeError("a JPEG larger than a phone's largest photo");
  const read = Array.from({ length: n }, (_, k) => {
    const hv = body[7 + k * 3] ?? 0x11;
    return { id: body[6 + k * 3] ?? 0, h: n === 1 ? 1 : hv >> 4, v: n === 1 ? 1 : hv & 15, tq: body[8 + k * 3] ?? 0 };
  });
  const [hmax, vmax] = [Math.max(...read.map((c) => c.h)), Math.max(...read.map((c) => c.v))];
  const [across, down] = [Math.ceil(w / (8 * hmax)), Math.ceil(h / (8 * vmax))];
  const comps = read.map((c): Comp => ({
    ...c,
    wide: Math.ceil((w * c.h) / hmax / 8),
    high: Math.ceil((h * c.v) / vmax / 8),
    stride: across * c.h,
    coefs: new Int16Array(across * c.h * down * c.v * 64),
    quant: null,
  }));
  return { w, h, progressive: marker === 0xc2, comps, across, down };
}

function scanned(s: Scan, f: Frame, picked: readonly { readonly c: Comp; readonly dc: number; readonly ac: number }[], every: number): void {
  const means = picked.map(() => 0);
  const block = (i: number, col: number, row: number): void => {
    const p = picked[i];
    if (p === undefined) return;
    const at = (row * p.c.stride + col) * 64;
    if (s.high === 0) means[i] = first(s, p.c.coefs, at, s.dc[p.dc], s.ac[p.ac], means[i] ?? 0);
    else if (s.from === 0) p.c.coefs[at] = (p.c.coefs[at] ?? 0) | (s.bits.read(1) << s.low);
    else further(s, p.c.coefs, at, s.ac[p.ac]);
  };
  const [only] = picked;
  const alone = picked.length === 1 && only !== undefined;
  const [across, down] = alone ? [only.c.wide, only.c.high] : [f.across, f.down];
  for (let u = 0; u < across * down; u++) {
    if (every > 0 && u > 0 && u % every === 0) {
      s.bits.restart();
      s.empty = 0;
      means.fill(0);
    }
    const [x, y] = [u % across, Math.floor(u / across)];
    if (alone) block(0, x, y);
    else
      picked.forEach(({ c }, i) => {
        for (let v = 0; v < c.v; v++) for (let h = 0; h < c.h; h++) block(i, x * c.h + h, y * c.v + v);
      });
  }
}

function planeOf(c: Comp, f: Frame): Plane {
  const [hmax, vmax] = [Math.max(...f.comps.map((x) => x.h)), Math.max(...f.comps.map((x) => x.v))];
  const [w, rows] = [Math.ceil((f.w * c.h) / hmax), Math.ceil((f.h * c.v) / vmax)];
  const quant = c.quant ?? new Uint16Array(64).fill(1);
  const samples = new Int16Array(w * rows);
  const out = new Float32Array(64);
  for (let row = 0; row < c.high; row++)
    for (let col = 0; col < c.wide; col++) {
      inverse(c.coefs, (row * c.stride + col) * 64, quant, out);
      const [tall, long] = [Math.min(8, rows - row * 8), Math.min(8, w - col * 8)];
      for (let y = 0; y < tall; y++)
        for (let x = 0; x < long; x++) samples[(row * 8 + y) * w + col * 8 + x] = Math.round((out[y * 8 + x] ?? 0) * 16);
    }
  return { id: c.id, h: c.h, v: c.v, w, rows, quant, samples };
}

/** The samples of a JPEG's file; it throws on one of a coding not read here. */
export function samplesOf(b: Uint8Array): Samples {
  const quants: Uint16Array[] = [];
  const [dc, ac]: [Table[], Table[]] = [[], []];
  let frame: Frame | null = null;
  let every = 0;
  for (const s of segmentsOf(b).segments) {
    const { body } = s;
    if (s.marker === 0xdb)
      for (let at = 0; at < body.length;) {
        const [wide, id] = [(body[at] ?? 0) >> 4, (body[at] ?? 0) & 15];
        const q = new Uint16Array(64);
        NATURAL.forEach((z, k) => (q[z] = wide > 0 ? u16(body, at + 1 + k * 2) : (body[at + 1 + k] ?? 1)));
        quants[id] = q;
        at += wide > 0 ? 129 : 65;
      }
    if (s.marker === 0xc4)
      for (let at = 0; at < body.length;) {
        const head = body[at] ?? 0;
        const counts = body.subarray(at + 1, at + 17);
        const n = counts.reduce((sum, v) => sum + v, 0);
        (head >> 4 === 0 ? dc : ac)[head & 15] = tableOf(counts, body.subarray(at + 17, at + 17 + n));
        at += 17 + n;
      }
    if (s.marker === 0xdd) every = u16(body, 0);
    if (s.marker >= 0xc0 && s.marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(s.marker)) frame = frameOf(s);
    if (s.marker !== 0xda || frame === null) continue;
    const n = body[0] ?? 0;
    const { comps } = frame;
    const picked = Array.from({ length: n }, (_, k) => {
      const c = comps.find((x) => x.id === body[1 + k * 2]);
      if (c === undefined) throw new RangeError("a JPEG's scan of no component");
      c.quant ??= quants[c.tq] ?? null;
      return { c, dc: (body[2 + k * 2] ?? 0) >> 4, ac: (body[2 + k * 2] ?? 0) & 15 };
    });
    const [from = 0, to = 63, bits = 0] = body.subarray(1 + n * 2);
    const { progressive } = frame;
    scanned(
      { bits: new Bits(b, s.from + 4 + body.length), dc: [...dc], ac: [...ac], from, to: progressive ? to : 63, high: progressive ? bits >> 4 : 0, low: progressive ? bits & 15 : 0, progressive, empty: 0 },
      frame,
      picked,
      every,
    );
  }
  if (frame === null) throw new RangeError("a JPEG with no picture");
  const read = frame;
  return { w: read.w, h: read.h, planes: read.comps.map((c) => planeOf(c, read)) };
}
