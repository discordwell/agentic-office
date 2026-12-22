// The cosine transform of a JPEG's blocks of eight by eight, both ways, with their quantization (ITU-T T.81, A.3.3), and
// the order in which a file codes a block's coefficients (Figure A.6).

/** The place in a block, row by row, of the k-th coefficient a file codes. */
export const NATURAL: Uint8Array = (() => {
  const out = new Uint8Array(64);
  let [x, y] = [0, 0];
  for (let k = 0; k < 64; k++) {
    out[k] = y * 8 + x;
    const up = (x + y) % 2 === 0;
    if (up && x === 7) y++;
    else if (up && y === 0) x++;
    else if (!up && y === 7) x++;
    else if (!up && x === 0) y++;
    else [x, y] = up ? [x + 1, y - 1] : [x - 1, y + 1];
  }
  return out;
})();

/** The k-th cosine at the n-th sample, scaled so that the transform's inverse is its transpose. */
const COS: Float32Array = Float32Array.from({ length: 64 }, (_, i) => {
  const [k, n] = [i >> 3, i & 7];
  return (k === 0 ? Math.SQRT1_2 : 1) * 0.5 * Math.cos(((2 * n + 1) * k * Math.PI) / 16);
});

const half = new Float32Array(64);

/** The samples of the block of coefficients at `at`, about nought, into `out`. */
export function inverse(coefs: Int16Array, at: number, quant: Uint16Array, out: Float32Array): void {
  for (let v = 0; v < 8; v++)
    for (let x = 0; x < 8; x++) {
      let sum = 0;
      for (let u = 0; u < 8; u++) sum += (coefs[at + v * 8 + u] ?? 0) * (quant[v * 8 + u] ?? 1) * (COS[u * 8 + x] ?? 0);
      half[v * 8 + x] = sum;
    }
  for (let y = 0; y < 8; y++)
    for (let x = 0; x < 8; x++) {
      let sum = 0;
      for (let v = 0; v < 8; v++) sum += (half[v * 8 + x] ?? 0) * (COS[v * 8 + y] ?? 0);
      out[y * 8 + x] = sum;
    }
}

/** The coefficients of a block of samples about nought, quantized, into `coefs` at `at`. */
export function forward(samples: Float32Array, quant: Uint16Array, coefs: Int16Array, at: number): void {
  for (let y = 0; y < 8; y++)
    for (let u = 0; u < 8; u++) {
      let sum = 0;
      for (let x = 0; x < 8; x++) sum += (samples[y * 8 + x] ?? 0) * (COS[u * 8 + x] ?? 0);
      half[y * 8 + u] = sum;
    }
  for (let v = 0; v < 8; v++)
    for (let u = 0; u < 8; u++) {
      let sum = 0;
      for (let y = 0; y < 8; y++) sum += (half[y * 8 + u] ?? 0) * (COS[v * 8 + y] ?? 0);
      coefs[at + v * 8 + u] = Math.round(sum / (quant[v * 8 + u] ?? 1));
    }
}
