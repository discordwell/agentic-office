// Byte arrays joined, and rows of samples deflated as a PNG's are, each with the filter that leaves the least of it.
import { zlibSync } from "fflate";

export function joined(parts: readonly Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.length;
  }
  return out;
}

const LARGE = 20_000_000;

/** The predictors tried on a row: none, the byte to the left, the byte above. */
const FILTERS = [0, 1, 2] as const;

/** `rows`, `stride` bytes each, deflated with PNG's filter byte before every row; `bpp`: bytes from a pixel to the next. */
export function pngRows(rows: Uint8Array, stride: number, bpp: number): Uint8Array {
  const height = stride === 0 ? 0 : Math.floor(rows.length / stride);
  const raw = new Uint8Array(height * (stride + 1));
  const tried = FILTERS.map(() => new Uint8Array(stride));
  for (let y = 0; y < height; y++) {
    const at = y * stride;
    let [best, least] = [0, Infinity];
    for (const f of FILTERS) {
      const out = tried[f] ?? new Uint8Array(stride);
      let sum = 0;
      for (let x = 0; x < stride; x++) {
        const from = f === 1 ? (x >= bpp ? (rows[at + x - bpp] ?? 0) : 0) : f === 2 && y > 0 ? (rows[at + x - stride] ?? 0) : 0;
        const v = ((rows[at + x] ?? 0) - from) & 0xff;
        out[x] = v;
        sum += v < 128 ? v : 256 - v;
      }
      if (sum < least) [best, least] = [f, sum];
    }
    raw[y * (stride + 1)] = best;
    raw.set(tried[best] ?? new Uint8Array(stride), y * (stride + 1) + 1);
  }
  // Past this the last few hundredths of size take twice the time.
  return zlibSync(raw, { level: raw.length > LARGE ? 3 : 6 });
}
