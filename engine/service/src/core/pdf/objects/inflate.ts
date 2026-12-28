// FlateDecode with PNG predictors (ISO 32000-2 7.4.4), for cross-reference streams: the core reads them before any
// library sees the bytes, and pdf-lib's decoder applies no predictor.
import { Inflate, inflateSync, unzlibSync } from "fflate";
import { numOf, type PdfDict } from "./value.ts";

/** What can be read of data that ends before its end, as some writers leave off its last bytes. */
function untilCut(data: Uint8Array): Uint8Array {
  const parts: Uint8Array[] = [];
  const reader = new Inflate((part) => parts.push(part));
  reader.push(data.subarray(2), false);
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.length;
  }
  if (out.length === 0) throw new Error("no data can be read");
  return out;
}

/** Zlib data, else raw deflate when the header is missing or damaged, else what stands before its end is cut off. */
export function inflate(data: Uint8Array): Uint8Array {
  try {
    return unzlibSync(data);
  } catch {
    try {
      return inflateSync(data.subarray(2));
    } catch {
      return untilCut(data);
    }
  }
}

const paeth = (a: number, b: number, c: number): number => {
  const p = a + b - c;
  const [pa, pb, pc] = [Math.abs(p - a), Math.abs(p - b), Math.abs(p - c)];
  if (pa <= pb && pa <= pc) return a;
  return pb <= pc ? b : c;
};

/** Undoes a PNG predictor of /DecodeParms: each row carries its filter byte first. */
export function unpredict(data: Uint8Array, parms: PdfDict | null): Uint8Array {
  const predictor = numOf(parms?.get("Predictor")) ?? 1;
  if (predictor < 2) return data;
  if (predictor < 10) throw new Error(`predictor ${predictor} (TIFF) is not read here`);
  const colors = numOf(parms?.get("Colors")) ?? 1;
  const bits = numOf(parms?.get("BitsPerComponent")) ?? 8;
  const columns = numOf(parms?.get("Columns")) ?? 1;
  const bpp = Math.max(1, Math.ceil((colors * bits) / 8));
  const width = Math.ceil((colors * bits * columns) / 8);
  const rows = Math.floor(data.length / (width + 1));
  const out = new Uint8Array(rows * width);
  for (let r = 0; r < rows; r++) unpredictRow(data, out, r, width, bpp);
  return out;
}

/** Row r of `out` from its filtered bytes in `data`, the row above already undone. */
function unpredictRow(
  data: Uint8Array,
  out: Uint8Array,
  r: number,
  width: number,
  bpp: number,
): void {
  const filter = data[r * (width + 1)] ?? 0;
  const at = (row: number, i: number): number =>
    row >= 0 && i >= 0 ? (out[row * width + i] ?? 0) : 0;
  for (let i = 0; i < width; i++) {
    const x = data[r * (width + 1) + 1 + i] ?? 0;
    out[r * width + i] =
      (x + predicted(filter, at(r, i - bpp), at(r - 1, i), at(r - 1, i - bpp))) & 0xff;
  }
}

function predicted(filter: number, a: number, b: number, c: number): number {
  switch (filter) {
    case 1:
      return a;
    case 2:
      return b;
    case 3:
      return Math.floor((a + b) / 2);
    case 4:
      return paeth(a, b, c);
    default:
      return 0;
  }
}
