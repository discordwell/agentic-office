// An edited part's bytes, and as they lie packed in an archive: worked out as they are asked for, and once. Those of a
// part in pieces (xml/pieces.ts) are packed a piece at a time, each with the text before it to look back on, and what
// came out for a piece is kept with it: a write packs the pieces it changed.
import { constants, deflateRawSync, inflateRawSync } from "node:zlib";
import { later } from "../later.ts";
import { encodeUtf8, encodeXmlText, type XmlEncoding } from "../xml/codec.ts";
import { joined, TextPiece, type Pieced } from "../xml/pieces.ts";
import { crc32, crcOfBoth } from "./crc32.ts";

export interface Packed {
  /** The DEFLATE stream, in stretches. */
  readonly stretches: readonly Uint8Array[];
  readonly compressedSize: number;
  readonly crc: number;
}
export interface PartData {
  readonly length: number;
  readonly bytes: Uint8Array;
  readonly packed: Packed;
  /** What `packed` holds was unpacked again and is what went in. */
  readonly isProven: boolean;
}

const LEVEL = 6;

export function wholeData(bytes: Uint8Array): PartData {
  const packed = later((): Packed => {
    const all = deflateRawSync(bytes, { level: LEVEL });
    return { stretches: [all], compressedSize: all.length, crc: crc32(bytes) };
  });
  return {
    length: bytes.length,
    bytes,
    isProven: false,
    get packed() {
      return packed();
    },
  };
}

/** How far DEFLATE looks back. */
const WINDOW = 1 << 15;

interface PackedPiece {
  readonly after: TextPiece | null;
  readonly isLast: boolean;
  readonly size: number;
  readonly crc: number;
  readonly deflated: Uint8Array;
}
const PACKED = new WeakMap<TextPiece, PackedPiece>();

/** A piece packed so that its stream goes on from that of the piece before it, and the next one's from its own. */
function packedPiece(p: TextPiece, after: TextPiece | null, isLast: boolean): PackedPiece {
  const had = PACKED.get(p);
  if (had !== undefined && had.after === after && had.isLast === isLast) return had;
  const bytes = encodeUtf8(p.text);
  const dictionary = after === null ? undefined : encodeUtf8(after.text.slice(-WINDOW)).slice(-WINDOW);
  const looks = dictionary === undefined ? {} : { dictionary };
  const finishFlush = isLast ? constants.Z_FINISH : constants.Z_SYNC_FLUSH;
  const deflated = deflateRawSync(bytes, { level: LEVEL, finishFlush, ...looks });
  const out = inflateRawSync(deflated, { finishFlush: constants.Z_SYNC_FLUSH, ...looks });
  if (Buffer.compare(out, bytes) !== 0) throw new Error("a part does not come out of the archive as it went in");
  const packed = { after, isLast, size: bytes.length, crc: crc32(bytes), deflated };
  PACKED.set(p, packed);
  return packed;
}

const SIZES = new WeakMap<TextPiece, number>();
function sizeOf(p: TextPiece): number {
  const size = SIZES.get(p) ?? Buffer.byteLength(p.text);
  SIZES.set(p, size);
  return size;
}

/** The ends of a part in pieces as pieces of their own, the same while the text is. */
const ENDS = new WeakMap<TextPiece, { readonly text: string; readonly end: TextPiece }[]>();
function endPiece(text: string, beside: TextPiece): TextPiece {
  const known = ENDS.get(beside) ?? [];
  const had = known.find((e) => e.text === text);
  if (had !== undefined) return had.end;
  const end = new TextPiece(text);
  ENDS.set(beside, [{ text, end }, ...known].slice(0, 4));
  return end;
}

export function piecedData(p: Pieced, encoding: XmlEncoding): PartData {
  const [first, last] = [p.pieces[0], p.pieces.at(-1)];
  if (encoding.form !== "utf-8" || encoding.bom || first === undefined || last === undefined)
    return wholeData(encodeXmlText(joined(p), encoding));
  const all = [endPiece(p.head, first), ...p.pieces, endPiece(p.tail, last)];
  const packed = later((): Packed => {
    const each = all.map((x, k) => packedPiece(x, all[k - 1] ?? null, k === all.length - 1));
    return {
      stretches: each.map((x) => x.deflated),
      compressedSize: each.reduce((n, x) => n + x.deflated.length, 0),
      crc: each.reduce((crc, x) => crcOfBoth(crc, x.crc, x.size), 0),
    };
  });
  const bytes = later(() => encodeXmlText(joined(p), encoding));
  return {
    length: all.reduce((n, x) => n + sizeOf(x), 0),
    isProven: true,
    get bytes() {
      return bytes();
    },
    get packed() {
      return packed();
    },
  };
}
