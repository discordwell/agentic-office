// A TIFF's samples as a PDF's image holds them, by what its PhotometricInterpretation says they are: grey from white
// or from black, colour, a palette, inks. Transparency is laid on white; any other extra sample is left out.
import type { Tiff } from "./tiff.ts";
import { OtherCoding, Unread, type ImageSpace, type PageImage } from "./types.ts";

const EXTRA = 338;
const COLOURS = 320;

export interface TiffRows {
  readonly rows: Uint8Array;
  readonly bits: PageImage["bits"];
  readonly space: ImageSpace;
  readonly inverted: boolean;
}

interface Kind {
  readonly t: "gray" | "rgb" | "cmyk";
  readonly channels: number;
  readonly inverted: boolean;
}
/** By PhotometricInterpretation: 0 white is zero, 1 black is zero, 2 RGB, 5 inks. */
const KINDS: Readonly<Record<number, Kind>> = {
  0: { t: "gray", channels: 1, inverted: true },
  1: { t: "gray", channels: 1, inverted: false },
  2: { t: "rgb", channels: 3, inverted: false },
  5: { t: "cmyk", channels: 4, inverted: false },
};

/** The palette as RGB triples: its reds, then its greens, then its blues, 16 bits each. */
function paletteOf(t: Tiff): Uint8Array {
  const map = t.ifd.numbers(COLOURS);
  const n = 1 << t.bits;
  if (t.bits > 8 || t.samples !== 1 || map.length < n * 3) throw new Unread("is damaged: its palette does not read");
  // The first 8 bits are the colour whether a writer repeats them in the last or leaves those zero; some write 8 alone.
  const shift = map.some((v) => v > 255) ? 8 : 0;
  return Uint8Array.from({ length: n * 3 }, (_, i) => (map[Math.floor(i / 3) + (i % 3) * n] ?? 0) >> shift);
}

/** The first `channels` of each pixel's samples at 8 bits, on white where the sample after them is its alpha. */
function eightBit(t: Tiff, rows: Uint8Array, channels: number): Uint8Array {
  const extra = t.ifd.numbers(EXTRA)[0] ?? 0;
  const alpha = t.samples > channels && (extra === 1 || extra === 2);
  const size = t.bits / 8;
  const high = size === 2 && t.little ? 1 : 0;
  const n = t.w * t.h;
  const out = new Uint8Array(n * channels);
  for (let i = 0; i < n; i++) {
    const at = i * t.samples * size + high;
    const a = alpha ? (rows[at + channels * size] ?? 255) : 255;
    for (let k = 0; k < channels; k++) {
      const v = rows[at + k * size] ?? 0;
      // 1: the colours are stored multiplied by the alpha already.
      out[i * channels + k] = a === 255 ? v : Math.min(255, Math.round((extra === 1 ? v : (v * a) / 255) + 255 - a));
    }
  }
  return out;
}

export function rowsOf(t: Tiff, rows: Uint8Array): TiffRows {
  if (t.photometric === 3) return { rows, bits: t.bits, space: { t: "indexed", rgb: paletteOf(t) }, inverted: false };
  const kind = KINDS[t.photometric];
  if (kind === undefined || t.samples < kind.channels)
    throw new OtherCoding(`is a TIFF in colours ao does not read (photometric ${t.photometric})`);
  const space: ImageSpace = { t: kind.t, icc: null };
  // A fax's rows and a scanner's grey are stored as a PDF holds them; more samples, or 16 bits, are brought to 8.
  return t.samples === kind.channels && t.bits <= 8
    ? { rows, bits: t.bits, space, inverted: kind.inverted }
    : { rows: eightBit(t, rows, kind.channels), bits: 8, space, inverted: kind.inverted };
}
