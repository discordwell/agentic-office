// A TIFF's JPEG strips as one JPEG (TIFF Technical Note 2): the tables stand in the directory or in each strip, and
// each strip is coded from fresh, as a JPEG's data after a restart marker is. So the strips' data goes one after the
// other, a restart marker between, under the first strip's frame at the whole picture's height.
import { joined } from "./bytes.ts";
import { segmentsOf, type Segment } from "./jpeg.ts";
import type { Tiff } from "./tiff.ts";
import { OtherCoding, Unread, type PageImage } from "./types.ts";

const TABLES = 347;
const SCAN = 0xda;
const isFrame = (s: Segment): boolean => s.marker === 0xc0 || s.marker === 0xc1;
const RESTARTS = 0xdd;
const YCBCR = 6;

/** A strip's coded data: its one scan, past the scan's own header. */
function scanOf(strip: Uint8Array): { readonly head: Uint8Array; readonly data: Uint8Array; readonly cut: boolean } {
  const { segments, cut } = segmentsOf(strip);
  const scans = segments.filter((s) => s.marker === SCAN);
  const [scan] = scans;
  if (scan === undefined || scans.length !== 1) throw new OtherCoding("is a TIFF of JPEG strips coded in a way ao does not read");
  const data = scan.from + 4 + scan.body.length;
  return { head: strip.subarray(scan.from, data), data: strip.subarray(data, scan.to), cut };
}

const word = (n: number): number[] => [n >> 8, n & 255];

/** The coded blocks a strip of `rows` rows holds, the count a restart marker comes after. */
function blocksIn(frame: Segment, w: number, rows: number): number {
  const n = frame.body[5] ?? 0;
  const sizes = Array.from({ length: n }, (_, k) => frame.body[7 + k * 3] ?? 0x11);
  // One component is coded in single blocks whatever its frame says.
  const [across, down] = n === 1 ? [1, 1] : [Math.max(...sizes.map((s) => s >> 4)), Math.max(...sizes.map((s) => s & 15))];
  if (rows % (8 * down) !== 0) throw new OtherCoding("is a TIFF of JPEG strips that end inside a block, which ao does not read");
  return Math.ceil(w / (8 * across)) * (rows / (8 * down));
}

type Joined = Pick<PageImage, "bits" | "space" | "inverted" | "data" | "cut">;

export function joinedJpeg(t: Tiff, strips: readonly Uint8Array[], rowsPerStrip: number): Joined {
  const given = t.ifd.bytes(TABLES);
  const [first] = strips;
  if (first === undefined) throw new Unread("holds no picture");
  const own = segmentsOf(first).segments.filter((s) => s.marker !== SCAN);
  const frame = own.find(isFrame);
  if (frame === undefined || frame.body[0] !== 8) throw new OtherCoding("is a TIFF of JPEG strips coded in a way ao does not read");
  const n = frame.body[5] ?? 0;
  if (t.planes || (n !== 1 && n !== 3 && n !== 4)) throw new OtherCoding("is a TIFF of JPEG strips in colours ao does not read");
  // The frame's height is the whole picture's.
  const sof = Uint8Array.from([0xff, frame.marker, ...word(frame.body.length + 2), ...frame.body]);
  sof.set([...word(t.h), ...word(t.w)], 5);
  const tables = [
    ...(given === null ? [] : segmentsOf(given).segments.map((s) => given.subarray(s.from, s.to))),
    ...own.filter((s) => s !== frame && s.marker !== RESTARTS).map((s) => first.subarray(s.from, s.to)),
  ];
  const parts = strips.map(scanOf);
  const every = strips.length > 1 ? blocksIn(frame, t.w, rowsPerStrip) : 0;
  if (every > 0xffff) throw new OtherCoding("is a TIFF of JPEG strips too large to join");
  const restarts = strips.length > 1 ? [Uint8Array.of(0xff, RESTARTS, 0, 4, ...word(every))] : [];
  const bytes = joined([
    Uint8Array.of(0xff, 0xd8),
    ...tables,
    sof,
    ...restarts,
    parts[0]?.head ?? new Uint8Array(0),
    ...parts.flatMap((p, i) => (i === 0 ? [p.data] : [Uint8Array.of(0xff, 0xd0 + ((i - 1) % 8)), p.data])),
    Uint8Array.of(0xff, 0xd9),
  ]);
  return {
    bits: 8,
    space: { t: n === 1 ? "gray" : n === 3 ? "rgb" : "cmyk", icc: null },
    inverted: false,
    data: { t: "jpeg", bytes, transform: n === 3 && t.photometric !== YCBCR ? 0 : null },
    cut: parts.some((p) => p.cut),
  };
}
