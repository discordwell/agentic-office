// A JPEG for a PDF's page: its picture data as it is, never decoded or compressed again. Its frame gives the size and
// the colours, its EXIF how the camera was held. The EXIF, XMP and maker's segments, and what a phone writes after the
// picture (a video, a depth map, a second picture), stay out of the PDF: they hold where and when a photo was taken.
import { joined } from "./bytes.ts";
import { orientationOf, tiffHead } from "./ifd.ts";
import { OtherCoding, Unread, type ImageSpace, type Orientation, type PageImage } from "./types.ts";

const u16 = (b: Uint8Array, at: number): number => ((b[at] ?? 0) << 8) | (b[at + 1] ?? 0);
const ascii = (b: Uint8Array, n: number): string => String.fromCharCode(...b.subarray(0, n));

/** Start of frame of the codings a PDF reader draws: baseline, extended and progressive, Huffman coded. */
const DRAWN: ReadonlySet<number> = new Set([0xc0, 0xc1, 0xc2]);
/** Every start of frame: C0 to CF but DHT (C4), JPG (C8) and DAC (CC). */
const isFrame = (m: number): boolean => m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc;

/** One segment, from its marker to its end; a scan's holds the coded data after it. */
export interface Segment {
  readonly marker: number;
  readonly from: number;
  readonly to: number;
  /** What follows the segment's length. */
  readonly body: Uint8Array;
}

/** The first marker at or after `at` in coded data, past stuffed bytes and restarts. */
function afterScan(b: Uint8Array, at: number): number {
  for (let i = at; i + 1 < b.length; i++) {
    const m = b[i + 1] ?? 0;
    if (b[i] === 0xff && m !== 0 && m !== 0xff && (m & 0xf8) !== 0xd0) return i;
  }
  return b.length;
}

/** The segments up to the picture's end, one at a time; and at the end whether the file ends before it. */
function* walked(b: Uint8Array): Generator<Segment, boolean, undefined> {
  let at = 2;
  while (at + 4 <= b.length) {
    if (b[at] !== 0xff) throw new Unread("is damaged: a JPEG segment does not start where the one before it ends");
    const marker = b[at + 1] ?? 0;
    if (marker === 0xff) {
      at++;
      continue;
    }
    if (marker === 0xd9) return false;
    const end = at + 2 + u16(b, at + 2);
    const to = marker === 0xda ? afterScan(b, end) : end;
    if (end > b.length) break;
    yield { marker, from: at, to, body: b.subarray(at + 4, end) };
    at = to;
  }
  return !(b[at] === 0xff && b[at + 1] === 0xd9);
}

/** The segments up to the picture's end, and whether the file ends before it. */
export function segmentsOf(b: Uint8Array): { readonly segments: Segment[]; readonly cut: boolean } {
  const [segments, walk] = [[] as Segment[], walked(b)];
  for (let s = walk.next(); ; s = walk.next()) {
    if (s.done === true) return { segments, cut: s.value };
    segments.push(s.value);
  }
}

interface Frame {
  readonly w: number;
  readonly h: number;
  /** The components' names. */
  readonly ids: readonly number[];
}

function frameOf(segments: readonly Segment[]): Frame {
  const sof = segments.find((s) => isFrame(s.marker));
  if (sof === undefined) throw new Unread("holds no picture");
  if (!DRAWN.has(sof.marker) || sof.body[0] !== 8)
    throw new OtherCoding("is a JPEG of a kind PDF readers do not draw (lossless, arithmetic coded or 12 bits a colour)");
  const n = sof.body[5] ?? 0;
  const ids = Array.from({ length: n }, (_, k) => sof.body[6 + k * 3] ?? 0);
  return { w: u16(sof.body, 3), h: u16(sof.body, 1), ids };
}

const EXIF = "Exif\0\0";
const PLACE = 0x8825;

/** What the EXIF says: how the picture stands, and whether it names a place. */
function exifOf(segments: readonly Segment[]): { readonly orientation: Orientation; readonly place: boolean } {
  const none = { orientation: 1, place: false } as const;
  const app1 = segments.find((s) => s.marker === 0xe1 && ascii(s.body, 6) === EXIF);
  if (app1 === undefined) return none;
  try {
    const head = tiffHead(app1.body.subarray(6));
    if (head === null) return none;
    const ifd = head.read(head.first);
    return { orientation: orientationOf(ifd), place: ifd.numbers(PLACE).length > 0 };
  } catch {
    return none;
  }
}

const ICC = "ICC_PROFILE\0";
const isIcc = (s: Segment): boolean => s.marker === 0xe2 && ascii(s.body, 12) === ICC;
const isAdobe = (s: Segment): boolean => s.marker === 0xee && ascii(s.body, 5) === "Adobe";

/** The colour space an ICC profile's header names, by the components a picture has. */
const PROFILED: Readonly<Record<number, string>> = { 1: "GRAY", 3: "RGB ", 4: "CMYK" };

/** `icc` where it is a profile for `n` components, else null. */
export const profileFor = (icc: Uint8Array, n: number): Uint8Array | null =>
  icc.length > 128 && ascii(icc.subarray(16), 4) === PROFILED[n] ? icc : null;

function iccOf(segments: readonly Segment[], n: number): Uint8Array | null {
  const parts = segments.filter(isIcc).sort((a, b) => (a.body[12] ?? 0) - (b.body[12] ?? 0));
  if (parts.length === 0 || parts.length !== parts[0]?.body[13]) return null;
  return profileFor(joined(parts.map((p) => p.body.subarray(14))), n);
}

/** Whether a JPEG has the four inks of print colours, and then whether it holds a profile for them; its picture unread. */
export function jpegInks(b: Uint8Array): { readonly profile: boolean } | null {
  const icc: Segment[] = [];
  for (const s of walked(b)) {
    if (isIcc(s)) icc.push(s);
    if (isFrame(s.marker) && s.body[5] !== 4) return null;
    if (isFrame(s.marker)) return { profile: iccOf(icc.length > 0 ? icc : segmentsOf(b).segments, 4) !== null };
  }
  return null;
}

function spaceOf(frame: Frame, icc: Uint8Array | null): ImageSpace {
  const n = frame.ids.length;
  if (n === 1) return { t: "gray", icc };
  if (n === 3) return { t: "rgb", icc };
  if (n === 4) return { t: "cmyk", icc };
  throw new OtherCoding(`is a JPEG of ${n} colour channels, which PDF readers do not draw`);
}

const isApp = (s: Segment): boolean => s.marker >= 0xe0 && s.marker <= 0xef;
const COMMENT = 0xfe;

/** The segments a PDF keeps: the picture's own, JFIF's head, the colour profile and Adobe's mark of the colours. */
const kept = (s: Segment): boolean =>
  isApp(s)
    ? isIcc(s) || isAdobe(s) || (s.marker === 0xe0 && ascii(s.body, 4) === "JFIF")
    : s.marker !== COMMENT;

/** How the camera that made a JPEG was held, as its EXIF says; 1, upright, where it says nothing. */
export const heldAs = (b: Uint8Array): Orientation => exifOf(segmentsOf(b).segments).orientation;

/** The segments beside its picture's own that a JPEG written anew keeps: JFIF's head, the colour profile, Adobe's mark. */
export const uprightKept = (b: Uint8Array): Uint8Array[] =>
  segmentsOf(b).segments.filter((s) => isApp(s) && kept(s)).map((s) => b.subarray(s.from, s.to));

export function readJpeg(b: Uint8Array): { readonly page: PageImage; readonly place: boolean } {
  const { segments, cut } = segmentsOf(b);
  const frame = frameOf(segments);
  if (frame.w === 0 || frame.h === 0) throw new Unread("holds no picture");
  if (!segments.some((s) => s.marker === 0xda)) throw new Unread("holds no picture data");
  const { orientation, place } = exifOf(segments);
  const adobe = segments.some(isAdobe);
  const bytes = joined([
    b.subarray(0, 2),
    ...segments.filter(kept).map((s) => b.subarray(s.from, s.to)),
    Uint8Array.of(0xff, 0xd9),
  ]);
  // With no mark of its colours, components named R, G and B are those, as libjpeg reads them; a PDF reader takes YCbCr.
  const plain = !adobe && String.fromCharCode(...frame.ids) === "RGB";
  const page: PageImage = {
    w: frame.w,
    h: frame.h,
    orientation,
    tall: 1,
    bits: 8,
    space: spaceOf(frame, iccOf(segments, frame.ids.length)),
    inverted: adobe && frame.ids.length === 4,
    data: { t: "jpeg", bytes, transform: plain ? 0 : null },
    cut,
  };
  return { page, place };
}
