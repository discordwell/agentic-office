// A picture file read by what its bytes say it is, whatever its name: a JPEG, a PNG or a TIFF gives its pages; any
// other kind is named, with how to make a JPEG of it.
import { readJpeg } from "./jpeg.ts";
import { readPng } from "./png.ts";
import { readTiff } from "./tiff.ts";
import { OtherCoding, Unread, type PictureRead } from "./types.ts";

const ascii = (b: Uint8Array, from: number, to: number): string => String.fromCharCode(...b.subarray(from, to));

type Reader = (b: Uint8Array, clear: boolean) => PictureRead;

const READERS: readonly { readonly is: (b: Uint8Array) => boolean; readonly read: Reader }[] = [
  {
    is: (b) => b[0] === 0xff && b[1] === 0xd8,
    read: (b) => {
      const { page, place } = readJpeg(b);
      return { ok: true, format: "JPEG", pages: [page], place };
    },
  },
  { is: (b) => ascii(b, 1, 8) === "PNG\r\n\x1a\n", read: (b, clear) => ({ ok: true, format: "PNG", pages: [readPng(b, clear)], place: false }) },
  {
    is: (b) => /^(?:II[*+]\0|MM\0[*+])$/u.test(ascii(b, 0, 4)),
    read: (b) => ({ ok: true, format: "TIFF", pages: readTiff(b), place: false }),
  },
];

/** What a kind ao does not read is called. */
function otherKind(b: Uint8Array): string | null {
  const brand = ascii(b, 4, 8) === "ftyp" ? ascii(b, 8, 12) : "";
  if (/^avi[fs]$/u.test(brand)) return "an AVIF picture";
  if (/^(?:hei[cxms]|hev[cxms]|mif1|msf1)$/u.test(brand)) return "a HEIC picture, as an iPhone takes them";
  if (ascii(b, 0, 4) === "RIFF" && ascii(b, 8, 12) === "WEBP") return "a WebP picture";
  if (/^GIF8/u.test(ascii(b, 0, 4))) return "a GIF";
  if (ascii(b, 0, 2) === "BM") return "a BMP picture";
  return ascii(b, 4, 8) === "jP  " ? "a JPEG 2000 picture" : null;
}

/** `clear`: what is clear in a PNG stays so (PageImage.alpha); else it is laid on white. */
export function readPicture(b: Uint8Array, clear = false): PictureRead {
  const reader = READERS.find((r) => r.is(b));
  if (reader === undefined) {
    const kind = otherKind(b);
    return kind === null
      ? { ok: false, why: "is not a picture ao knows", kind: false }
      : { ok: false, why: `is ${kind}, which ao cannot read`, kind: true };
  }
  try {
    return reader.read(b, clear);
  } catch (e) {
    if (e instanceof Unread) return { ok: false, why: e.message, kind: e instanceof OtherCoding };
    // A header whose numbers point past the file's end.
    if (e instanceof RangeError) return { ok: false, why: "is damaged or cut short", kind: false };
    throw e;
  }
}
