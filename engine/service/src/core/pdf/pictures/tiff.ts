// A TIFF for a PDF's pages (TIFF 6.0): each of its pictures a page, a smaller copy or a mask of one passed over. Fax
// coding, LZW, PackBits, Deflate and plain samples are unpacked and deflated as a PDF holds them; JPEG strips are
// joined into one JPEG with their data as it is (tiff-jpeg.ts). What a scanner does not write (floating point, tiles
// of JPEG, more than 16 bits) is named.
import { pngRows } from "./bytes.ts";
import { faxRows, type Fax } from "./ccitt.ts";
import { orientationOf, tiffHead, type Ifd } from "./ifd.ts";
import { profileFor } from "./jpeg.ts";
import { rowsOf } from "./tiff-colour.ts";
import { CODINGS, reversedBits, undoPredictor } from "./tiff-data.ts";
import { joinedJpeg } from "./tiff-jpeg.ts";
import { OtherCoding, Unread, type ImageSpace, type PageImage } from "./types.ts";

const TAG = {
  subfile: 254,
  width: 256,
  height: 257,
  bits: 258,
  compression: 259,
  photometric: 262,
  fillOrder: 266,
  stripAt: 273,
  samples: 277,
  rowsPerStrip: 278,
  stripBytes: 279,
  across: 282,
  down: 283,
  planar: 284,
  faxOptions: 292,
  predictor: 317,
  tileWidth: 322,
  tileHeight: 323,
  tileAt: 324,
  tileBytes: 325,
  icc: 34675,
} as const;

/** One picture's facts, checked. */
export interface Tiff {
  readonly ifd: Ifd;
  readonly file: Uint8Array;
  readonly little: boolean;
  readonly w: number;
  readonly h: number;
  readonly bits: 1 | 2 | 4 | 8 | 16;
  readonly samples: number;
  readonly photometric: number;
  /** Each sample's plane apart from the others'. */
  readonly planes: boolean;
}

/** A strip or a tile: where it stands, its size in pixels, its packed bytes. */
interface Piece {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
  readonly plane: number;
  readonly packed: Uint8Array;
}

const DEPTHS: ReadonlySet<number> = new Set([1, 2, 4, 8, 16]);
const FAX: Readonly<Record<number, Fax["as"]>> = { 2: "rows", 3: "group3", 4: "group4" };
const JPEG_IN_TIFF = 7;

function tiffOf(ifd: Ifd, file: Uint8Array): Tiff {
  const [w, h] = [ifd.number(TAG.width, 0), ifd.number(TAG.height, 0)];
  const samples = ifd.number(TAG.samples, 1);
  const depths = ifd.numbers(TAG.bits);
  const bits = depths[0] ?? 1;
  if (w === 0 || h === 0) throw new Unread("holds no picture");
  if (!DEPTHS.has(bits) || depths.some((b) => b !== bits) || (samples > 1 && bits < 8))
    throw new OtherCoding(`is a TIFF of ${depths.join(", ")} bits a sample, which ao does not read`);
  if (ifd.number(339, 1) !== 1) throw new OtherCoding("is a TIFF of signed or floating point samples, which ao does not read");
  return {
    ifd,
    file,
    little: file[0] === 0x49,
    w,
    h,
    bits: bits as Tiff["bits"],
    samples,
    photometric: ifd.number(TAG.photometric, 1),
    planes: samples > 1 && ifd.number(TAG.planar, 1) === 2,
  };
}

function piecesOf(t: Tiff): Piece[] {
  const { ifd } = t;
  const tiled = ifd.numbers(TAG.tileAt).length > 0;
  const at = ifd.numbers(tiled ? TAG.tileAt : TAG.stripAt);
  const sizes = ifd.numbers(tiled ? TAG.tileBytes : TAG.stripBytes);
  const pw = tiled ? ifd.number(TAG.tileWidth, t.w) : t.w;
  const ph = tiled ? ifd.number(TAG.tileHeight, t.h) : Math.min(t.h, ifd.number(TAG.rowsPerStrip, t.h) || t.h);
  const [across, down] = [Math.ceil(t.w / pw), Math.ceil(t.h / ph)];
  const planes = t.planes ? t.samples : 1;
  if (at.length < across * down * planes) throw new Unread("is damaged: parts of its picture are not in it");
  return Array.from({ length: across * down * planes }, (_, i) => {
    const k = i % (across * down);
    const row = Math.floor(k / across);
    const from = at[i] ?? 0;
    // One strip whose length is not given runs to the file's end, as old writers leave it.
    const n = sizes[i] ?? t.file.length - from;
    if (from + n > t.file.length) throw new Unread("is cut short: it ends before its picture does");
    return {
      x: (k % across) * pw,
      y: row * ph,
      w: pw,
      h: tiled ? ph : Math.min(ph, t.h - row * ph),
      plane: Math.floor(i / (across * down)),
      packed: t.file.subarray(from, from + n),
    };
  });
}

const strideOf = (w: number, samples: number, bits: number): number => Math.ceil((w * samples * bits) / 8);

/** One piece's rows of samples, `inPiece` samples a pixel. */
function unpacked(t: Tiff, p: Piece, inPiece: number): { readonly rows: Uint8Array; readonly cut: boolean } {
  const compression = t.ifd.number(TAG.compression, 1);
  const packed = t.ifd.number(TAG.fillOrder, 1) === 2 ? reversedBits(p.packed) : p.packed;
  const fax = FAX[compression];
  if (fax !== undefined) {
    const mixed = compression === 3 && (t.ifd.number(TAG.faxOptions, 0) & 1) === 1;
    return faxRows(packed, { w: p.w, h: p.h, as: fax, mixed });
  }
  const read = CODINGS[compression];
  if (read === undefined) throw new OtherCoding(`is a TIFF packed in a way ao does not read (compression ${compression})`);
  const stride = strideOf(p.w, inPiece, t.bits);
  const rows = read(packed, stride * p.h);
  if (t.ifd.number(TAG.predictor, 1) === 2) undoPredictor(rows, stride, inPiece, t.bits, t.little);
  return { rows, cut: false };
}

/** Every piece's samples in the picture's own rows, planes put together. */
function samplesOf(t: Tiff): { readonly rows: Uint8Array; readonly cut: boolean } {
  const pieces = piecesOf(t);
  const stride = strideOf(t.w, t.samples, t.bits);
  const only = pieces[0];
  if (pieces.length === 1 && only !== undefined && only.w === t.w) return unpacked(t, only, t.samples);
  const rows = new Uint8Array(stride * t.h);
  const inPiece = t.planes ? 1 : t.samples;
  let cut = false;
  for (const p of pieces) {
    const part = unpacked(t, p, inPiece);
    cut ||= part.cut;
    const from = strideOf(p.w, inPiece, t.bits);
    const high = Math.min(p.h, t.h - p.y);
    for (let y = 0; y < high; y++) {
      const row = part.rows.subarray(y * from, (y + 1) * from);
      const at = (p.y + y) * stride;
      if (t.planes) spread(rows, at, row, p, t);
      else {
        // A tile starts at a whole byte: its width is a multiple of 16.
        const left = strideOf(p.x, t.samples, t.bits);
        rows.set(row.subarray(0, Math.max(0, stride - left)), at + left);
      }
    }
  }
  return { rows, cut };
}

/** One plane's row into every `samples`th sample of the picture's row at `at`. */
function spread(rows: Uint8Array, at: number, row: Uint8Array, p: Piece, t: Tiff): void {
  const size = t.bits / 8;
  for (let x = 0; x < p.w && p.x + x < t.w; x++)
    for (let k = 0; k < size; k++) rows[at + ((p.x + x) * t.samples + p.plane) * size + k] = row[x * size + k] ?? 0;
}

/** A pixel's height over its width, from the pixels to the inch each way: a fax's rows stand further apart. */
function tallOf(ifd: Ifd): number {
  const [across, down] = [ifd.number(TAG.across, 0), ifd.number(TAG.down, 0)];
  const tall = across > 0 && down > 0 ? across / down : 1;
  return tall > 0.2 && tall < 5 ? tall : 1;
}

const channelsOf = (s: ImageSpace): number => (s.t === "rgb" ? 3 : s.t === "cmyk" ? 4 : 1);

/** The colours of a page's samples with the directory's colour profile, where it is one for them. */
function profiled(space: ImageSpace, ifd: Ifd): ImageSpace {
  const icc = space.t === "indexed" ? null : ifd.bytes(TAG.icc);
  return space.t === "indexed" || icc === null ? space : { ...space, icc: profileFor(icc, channelsOf(space)) };
}

function pageOf(t: Tiff): PageImage {
  const page = { w: t.w, h: t.h, orientation: orientationOf(t.ifd), tall: tallOf(t.ifd) };
  if (t.ifd.number(TAG.compression, 1) === JPEG_IN_TIFF) {
    if (t.ifd.numbers(TAG.tileAt).length > 0) throw new OtherCoding("is a TIFF in tiles of JPEG, which ao does not read");
    const jpeg = joinedJpeg(t, piecesOf(t).map((p) => p.packed), t.ifd.number(TAG.rowsPerStrip, t.h));
    return { ...jpeg, ...page, space: profiled(jpeg.space, t.ifd) };
  }
  const { rows, cut } = samplesOf(t);
  const drawn = rowsOf(t, rows);
  const space = profiled(drawn.space, t.ifd);
  const channels = channelsOf(space);
  const stride = strideOf(t.w, channels, drawn.bits);
  return {
    ...page,
    bits: drawn.bits,
    space,
    inverted: drawn.inverted,
    data: { t: "png_rows", bytes: pngRows(drawn.rows, stride, Math.max(1, (channels * drawn.bits) >> 3)) },
    cut,
  };
}

/** A directory of a smaller copy of another page, or of a mask. */
const PASSED = 0b101;

export function readTiff(b: Uint8Array): PageImage[] {
  if (new DataView(b.buffer, b.byteOffset, b.byteLength).getUint16(2, b[0] === 0x49) === 43)
    throw new OtherCoding("is a BigTIFF, which ao does not read");
  const head = tiffHead(b);
  if (head === null) throw new Unread("is damaged: its TIFF header does not read");
  const pages: PageImage[] = [];
  const seen = new Set<number>();
  for (let at = head.first; at !== 0 && !seen.has(at); ) {
    seen.add(at);
    const ifd = head.read(at);
    if ((ifd.number(TAG.subfile, 0) & PASSED) === 0) pages.push(pageOf(tiffOf(ifd, b)));
    at = ifd.next;
  }
  if (pages.length === 0) throw new Unread("holds no picture");
  return pages;
}
