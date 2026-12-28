// A picture's file as a Word document takes one: its kind by its bytes, its pixels, and its own size on paper. That is
// its pixels at the resolution the file states, as Word reads it, else at Word's 96 to an inch.
import { tiffHead } from "../pdf/pictures/ifd.ts";
import { isSvg, pixelSize } from "../pml/image-size.ts";

export interface PictureFile {
  readonly ext: "png" | "jpeg" | "gif" | "tiff";
  readonly type: string;
  /** Pixels across and down. */
  readonly w: number;
  readonly h: number;
  /** Its own size, in points. */
  readonly width: number;
  readonly height: number;
}
/** Why bytes are no picture a Word document takes: another kind, named where it is known, or one cut short. */
export type NoPicture = { readonly why: "svg" | "kind" | "cut" | "too_large"; readonly kind?: string };

export const MAX_PICTURE_BYTES: number = 25 * 1024 * 1024;
const SCREEN = 96;
/** A resolution below or above these says nothing of a picture's size: a scanner's or a camera's slip. */
const [LEAST, MOST] = [30, 4800];

const ascii = (b: Uint8Array, from: number, to: number): string => String.fromCharCode(...b.subarray(from, to));
const view = (b: Uint8Array): DataView => new DataView(b.buffer, b.byteOffset, b.byteLength);

/** Dots to an inch across and down. */
type Dots = readonly [number, number];

/** A PNG's chunks to its last one; null where the file ends before it. */
function pngDots(b: Uint8Array): Dots | null {
  const v = view(b);
  let dots: Dots = [0, 0];
  for (let at = 8; at + 12 <= b.length; at += 12 + v.getUint32(at)) {
    const kind = ascii(b, at + 4, at + 8);
    if (kind === "IEND") return dots;
    // Its unit is the metre, or none, where it gives a pixel's shape alone.
    if (kind === "pHYs" && b[at + 16] === 1) dots = [v.getUint32(at + 8) * 0.0254, v.getUint32(at + 12) * 0.0254];
  }
  return null;
}

/** The resolution of a JPEG's JFIF head; null where the file ends before its picture data. */
function jpegDots(b: Uint8Array): Dots | null {
  const v = view(b);
  let dots: Dots = [0, 0];
  for (let at = 2; at + 4 <= b.length; at += 2 + v.getUint16(at + 2)) {
    while (b[at + 1] === 0xff) at++;
    const marker = b[at + 1] ?? 0;
    if (b[at] !== 0xff) return null;
    if (marker === 0xda) return dots;
    const unit = b[at + 11] === 1 ? 1 : b[at + 11] === 2 ? 2.54 : 0;
    if (marker === 0xe0 && ascii(b, at + 4, at + 8) === "JFIF")
      dots = [v.getUint16(at + 12) * unit, v.getUint16(at + 14) * unit];
  }
  return null;
}

const TIFF = { width: 256, height: 257, across: 282, down: 283, unit: 296 } as const;

function tiffFacts(b: Uint8Array): { readonly w: number; readonly h: number; readonly dots: Dots } | null {
  const head = tiffHead(b);
  if (head === null) return null;
  const ifd = head.read(head.first);
  const unit = ifd.number(TIFF.unit, 2) === 3 ? 2.54 : ifd.number(TIFF.unit, 2) === 2 ? 1 : 0;
  const dots: Dots = [ifd.number(TIFF.across, 0) * unit, ifd.number(TIFF.down, 0) * unit];
  return { w: ifd.number(TIFF.width, 0), h: ifd.number(TIFF.height, 0), dots };
}

const KINDS: readonly (readonly [string, (b: Uint8Array) => boolean])[] = [
  ["a WebP picture", (b) => ascii(b, 0, 4) === "RIFF" && ascii(b, 8, 12) === "WEBP"],
  ["an AVIF picture", (b) => /^ftypavi[fs]$/u.test(ascii(b, 4, 12))],
  ["a HEIC picture", (b) => /^ftyp(?:hei[cxms]|hev[cxms]|mif1|msf1)$/u.test(ascii(b, 4, 12))],
  ["a BMP picture", (b) => ascii(b, 0, 2) === "BM"],
  ["a PDF", (b) => ascii(b, 0, 5) === "%PDF-"],
];

/** The bytes read as a picture for a Word document, or why they are none. */
export function pictureFile(b: Uint8Array): PictureFile | NoPicture {
  if (b.length > MAX_PICTURE_BYTES) return { why: "too_large" };
  if (isSvg(b)) return { why: "svg" };
  const made = (ext: PictureFile["ext"], px: { readonly w: number; readonly h: number } | null, dots: Dots | null): PictureFile | NoPicture => {
    if (px === null || dots === null || px.w === 0 || px.h === 0) return { why: "cut" };
    const [x, y] = dots.every((d) => d >= LEAST && d <= MOST) ? dots : [SCREEN, SCREEN];
    return { ext, type: `image/${ext}`, w: px.w, h: px.h, width: (px.w / x) * 72, height: (px.h / y) * 72 };
  };
  try {
    if (b[0] === 0x89 && ascii(b, 1, 4) === "PNG") return made("png", pixelSize(b), pngDots(b));
    if (b[0] === 0xff && b[1] === 0xd8) return made("jpeg", pixelSize(b), jpegDots(b));
    if (/^GIF8[79]a$/u.test(ascii(b, 0, 6))) return made("gif", pixelSize(b), [0, 0]);
    if (/^(?:II\*\0|MM\0\*)$/u.test(ascii(b, 0, 4))) {
      const t = tiffFacts(b);
      return made("tiff", t, t?.dots ?? null);
    }
  } catch {
    // A header whose numbers point past the file's end.
    return { why: "cut" };
  }
  const kind = KINDS.find(([, is]) => is(b))?.[0];
  return kind === undefined ? { why: "kind" } : { why: "kind", kind };
}
