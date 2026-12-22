// A JPEG's file from its components' samples: baseline, one scan, each table of codes made for this picture's own
// coefficients (ITU-T T.81, Annex K.2), so that the file is no larger than it was.
import { forward, NATURAL } from "./dct.ts";
import type { Plane, Samples } from "./jpeg-read.ts";

/** Bytes written one after another. */
class Out {
  private b = new Uint8Array(1 << 16);
  private at = 0;
  private held = 0;
  private n = 0;
  byte(v: number): void {
    if (this.at === this.b.length) {
      const more = new Uint8Array(this.b.length * 2);
      more.set(this.b);
      this.b = more;
    }
    this.b[this.at++] = v;
  }
  bytes(vs: Iterable<number>): void {
    for (const v of vs) this.byte(v);
  }
  segment(marker: number, body: readonly number[]): void {
    this.bytes([0xff, marker, (body.length + 2) >> 8, (body.length + 2) & 0xff, ...body]);
  }
  /** `n` bits of coded data, a byte of all ones followed by a nought. */
  bits(v: number, n: number): void {
    for (let left = n; left > 0;) {
      const take = Math.min(left, 8 - this.n);
      left -= take;
      this.held = (this.held << take) | ((v >> left) & ((1 << take) - 1));
      this.n += take;
      if (this.n < 8) return;
      this.byte(this.held);
      if (this.held === 0xff) this.byte(0);
      [this.held, this.n] = [0, 0];
    }
  }
  /** The bits of the last byte filled with ones. */
  end(): void {
    if (this.n > 0) this.bits(0xff, 8 - this.n);
  }
  whole(): Uint8Array {
    return this.b.slice(0, this.at);
  }
}

interface Codes {
  /** How many codes there are of each length, 1 to 16, and the symbols by their codes. */
  readonly counts: readonly number[];
  readonly symbols: readonly number[];
  /** Each symbol's code and its length. */
  readonly code: Uint16Array;
  readonly size: Uint8Array;
}

/** The shortest codes for symbols that come up so often, none longer than sixteen bits, and none all ones. */
function codesFor(seen: Float64Array): Codes {
  const often = [...seen, 1];
  const lengths = often.map(() => 0);
  const groups = often.flatMap((n, s) => (n === 0 ? [] : [{ n, of: [s] }]));
  while (groups.length > 1) {
    groups.sort((a, b) => b.n - a.n || (a.of[0] ?? 0) - (b.of[0] ?? 0));
    const [x, y] = [groups.pop(), groups.pop()];
    if (x === undefined || y === undefined) break;
    const of = [...x.of, ...y.of];
    for (const s of of) lengths[s] = (lengths[s] ?? 0) + 1;
    groups.push({ n: x.n + y.n, of });
  }
  const bits = Array.from({ length: 258 }, (_, l) => lengths.filter((x) => x === l).length);
  for (let l = 257; l > 16; l--)
    while ((bits[l] ?? 0) > 0) {
      let j = l - 2;
      while ((bits[j] ?? 0) === 0) j--;
      bits[l] = (bits[l] ?? 0) - 2;
      bits[l - 1] = (bits[l - 1] ?? 0) + 1;
      bits[j + 1] = (bits[j + 1] ?? 0) + 2;
      bits[j] = (bits[j] ?? 0) - 1;
    }
  // The code of all ones is no symbol's: the longest is taken off.
  const longest = bits.findLastIndex((n, l) => n > 0 && l > 0 && l <= 16);
  bits[longest] = (bits[longest] ?? 0) - 1;
  const counts = bits.slice(1, 17);
  const symbols = lengths
    .flatMap((l, s) => (l > 0 && s < 256 ? [{ l, s }] : []))
    .sort((a, b) => a.l - b.l || a.s - b.s)
    .map((x) => x.s);
  const [code, size] = [new Uint16Array(256), new Uint8Array(256)];
  let [next, k] = [0, 0];
  counts.forEach((n, i) => {
    for (let j = 0; j < n; j++) {
      const s = symbols[k++] ?? 0;
      [code[s], size[s]] = [next++, i + 1];
    }
    next <<= 1;
  });
  return { counts, symbols, code, size };
}

/** One component's coefficients, block by block, padded to whole units with the samples at its edges. */
function coefsOf(p: Plane, across: number, down: number): Int16Array {
  const [wide, high] = [across * p.h, down * p.v];
  const out = new Int16Array(wide * high * 64);
  const block = new Float32Array(64);
  for (let row = 0; row < high; row++)
    for (let col = 0; col < wide; col++) {
      for (let y = 0; y < 8; y++) {
        const from = Math.min(p.rows - 1, row * 8 + y) * p.w;
        for (let x = 0; x < 8; x++) block[y * 8 + x] = (p.samples[from + Math.min(p.w - 1, col * 8 + x)] ?? 0) / 16;
      }
      forward(block, p.quant, out, (row * wide + col) * 64);
    }
  return out;
}

type Symbol = (kind: 0 | 1, table: number, symbol: number, extra: number, bits: number) => void;

const bitsIn = (v: number): number => 32 - Math.clz32(Math.abs(v));
const extraOf = (v: number, n: number): number => (v < 0 ? v + (1 << n) - 1 : v);

/** One block's symbols, a coefficient's own bits with each. */
function symbols(c: Int16Array, at: number, before: number, table: number, to: Symbol): void {
  const step = (c[at] ?? 0) - before;
  to(0, table, bitsIn(step), extraOf(step, bitsIn(step)), bitsIn(step));
  let run = 0;
  for (let k = 1; k < 64; k++) {
    const v = c[at + (NATURAL[k] ?? 0)] ?? 0;
    if (v === 0) {
      run++;
      continue;
    }
    for (; run > 15; run -= 16) to(1, table, 0xf0, 0, 0);
    to(1, table, (run << 4) | bitsIn(v), extraOf(v, bitsIn(v)), bitsIn(v));
    run = 0;
  }
  if (run > 0) to(1, table, 0, 0, 0);
}

/** `kept`: segments of the file before, as they are, which come first. */
export function jpegOf({ w, h, planes }: Samples, kept: readonly Uint8Array[]): Uint8Array {
  const [hmax, vmax] = [Math.max(...planes.map((p) => p.h)), Math.max(...planes.map((p) => p.v))];
  const [across, down] = [Math.ceil(w / (8 * hmax)), Math.ceil(h / (8 * vmax))];
  const coefs = planes.map((p) => coefsOf(p, across, down));
  const scan = (to: Symbol): void => {
    const means = planes.map(() => 0);
    for (let row = 0; row < down; row++)
      for (let col = 0; col < across; col++)
        planes.forEach((p, i) => {
          const c = coefs[i] ?? new Int16Array(64);
          for (let v = 0; v < p.v; v++)
            for (let x = 0; x < p.h; x++) {
              const at = ((row * p.v + v) * across * p.h + col * p.h + x) * 64;
              symbols(c, at, means[i] ?? 0, i === 0 ? 0 : 1, to);
              means[i] = c[at] ?? 0;
            }
        });
  };
  const tables = planes.length === 1 ? [0] : [0, 1];
  const seen = [0, 1].map(() => tables.map(() => new Float64Array(256)));
  scan((kind, table, symbol) => {
    const n = seen[kind]?.[table];
    if (n !== undefined) n[symbol] = (n[symbol] ?? 0) + 1;
  });
  const codes = seen.map((kind) => kind.map(codesFor));
  const out = new Out();
  out.bytes([0xff, 0xd8]);
  kept.forEach((s) => out.bytes(s));
  const deep = planes.some((p) => p.quant.some((q) => q > 255));
  planes.forEach((p, i) => out.segment(0xdb, [(deep ? 16 : 0) | i, ...[...NATURAL].flatMap((z) => (deep ? [(p.quant[z] ?? 0) >> 8, (p.quant[z] ?? 0) & 0xff] : [p.quant[z] ?? 0]))]));
  out.segment(deep ? 0xc1 : 0xc0, [8, h >> 8, h & 0xff, w >> 8, w & 0xff, planes.length, ...planes.flatMap((p, i) => [p.id, (p.h << 4) | p.v, i])]);
  codes.forEach((kind, k) => kind.forEach((c, t) => out.segment(0xc4, [(k << 4) | t, ...c.counts, ...c.symbols])));
  out.segment(0xda, [planes.length, ...planes.flatMap((p, i) => [p.id, i === 0 ? 0 : 0x11]), 0, 63, 0]);
  scan((kind, table, symbol, extra, bits) => {
    const c = codes[kind]?.[table];
    out.bits(c?.code[symbol] ?? 0, c?.size[symbol] ?? 0);
    out.bits(extra, bits);
  });
  out.end();
  out.bytes([0xff, 0xd9]);
  return out.whole();
}
