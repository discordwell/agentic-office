// An edited part's bytes, and as they lie packed in an archive: worked out as they are asked for, and once. A part in
// pieces of text (xml/pieces.ts) is packed to the very bytes pieces.ts packs it to whole, and what came out is kept with
// the text it is of: a write packs what it changed.
import { later } from "../later.ts";
import { encodeUtf8, encodeXmlText, type XmlEncoding } from "../xml/codec.ts";
import { joined, TextPiece, type Pieced } from "../xml/pieces.ts";
import { crc32, crcOfBoth } from "./crc32.ts";
import { beginsPiece, deflated, isInPieces, LAST_BLOCK, LONG_SHEET, packedBeside, packedPiece, ROW, rowNumber } from "./pieces.ts";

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
  /** Packs what `packed` will ask for on the platform's own threads, while this one waits or works. */
  readonly packAhead?: () => Promise<void>;
}

export function wholeData(bytes: Uint8Array): PartData {
  const packed = later((): Packed => {
    const all = deflated(bytes);
    return { stretches: [all], compressedSize: all.length, crc: crc32(bytes) };
  });
  return {
    length: bytes.length,
    bytes,
    get isProven() {
      return isInPieces(bytes);
    },
    get packed() {
      return packed();
    },
  };
}

/** What a text says of the packing: its bytes' number, the first and the last row it has, and at which others a piece begins. */
interface Said {
  readonly size: number;
  /** Null for a text without rows. */
  readonly rows: { readonly at: number; readonly first: number; readonly last: number } | null;
  readonly cuts: readonly number[];
}
const SAID = new WeakMap<TextPiece, Said>();

function said(p: TextPiece): Said {
  const had = SAID.get(p);
  if (had !== undefined) return had;
  const text = p.text;
  const cuts: number[] = [];
  const at = text.indexOf(ROW);
  const code = (k: number): number => text.charCodeAt(k);
  const first = at < 0 ? 0 : rowNumber(code, at);
  let last = first;
  for (let i = at < 0 ? -1 : text.indexOf(ROW, at + ROW.length); i >= 0; i = text.indexOf(ROW, i + ROW.length)) {
    const n = rowNumber(code, i);
    if (beginsPiece(last, n)) cuts.push(i);
    last = n;
  }
  const out = { size: Buffer.byteLength(text), rows: at < 0 ? null : { at, first, last }, cuts };
  SAID.set(p, out);
  return out;
}

/** From where to where a text goes into a piece of the packing. */
interface Bit {
  readonly of: TextPiece;
  readonly from: number;
  readonly to: number;
}
interface Stretch {
  readonly bits: readonly Bit[];
  readonly size: number;
  readonly crc: number;
  readonly packed: Uint8Array;
}
/** The pieces packed that begin in each text. */
const PACKED = new WeakMap<TextPiece, readonly Stretch[]>();
const isSame = (a: readonly Bit[], b: readonly Bit[]): boolean =>
  a.length === b.length && a.every((x, k) => x.of === b[k]?.of && x.from === b[k].from && x.to === b[k].to);

function packed(bits: readonly Bit[], now: Map<TextPiece, Stretch[]>): Stretch {
  const first = (bits[0] as Bit).of;
  const had = PACKED.get(first)?.find((s) => isSame(s.bits, bits)) ?? packedAnew(bits);
  const own = now.get(first);
  if (own === undefined) now.set(first, [had]);
  else own.push(had);
  return had;
}
const bytesOf = (bits: readonly Bit[]): Uint8Array => encodeUtf8(bits.map((b) => b.of.source.slice(b.of.from + b.from, b.of.from + b.to)).join(""));
const stretchOf = (bits: readonly Bit[], bytes: Uint8Array, packed: Uint8Array): Stretch => ({ bits, size: bytes.length, crc: crc32(bytes), packed });
function packedAnew(bits: readonly Bit[]): Stretch {
  const bytes = bytesOf(bits);
  return stretchOf(bits, bytes, packedPiece(bytes));
}

/** So many pieces are packed at once: more than there are threads for it, and few enough to hold their bytes. */
const AT_ONCE = 8;
/** Those that are being packed, by the text they begin in. */
const PACKING = new WeakMap<TextPiece, readonly { readonly bits: readonly Bit[]; readonly done: Promise<void> }[]>();
async function packedAhead(texts: readonly TextPiece[]): Promise<void> {
  const left = bitsOf(texts).filter((bits) => PACKED.get((bits[0] as Bit).of)?.some((s) => isSame(s.bits, bits)) !== true);
  const pack = (bits: readonly Bit[]): Promise<void> => {
    const first = (bits[0] as Bit).of;
    const had = PACKING.get(first)?.find((p) => isSame(p.bits, bits));
    if (had !== undefined) return had.done;
    const bytes = bytesOf(bits);
    const done = packedBeside(bytes).then((out) => void PACKED.set(first, [...(PACKED.get(first) ?? []), stretchOf(bits, bytes, out)]));
    PACKING.set(first, [...(PACKING.get(first) ?? []), { bits, done }]);
    return done;
  };
  let at = 0;
  const lane = async (): Promise<void> => {
    for (let bits = left[at++]; bits !== undefined; bits = left[at++]) await pack(bits);
  };
  await Promise.all(Array.from({ length: Math.min(AT_ONCE, left.length) }, lane));
}

function stretchesOf(texts: readonly TextPiece[]): Stretch[] {
  const now = new Map<TextPiece, Stretch[]>();
  const out = bitsOf(texts).map((bits) => packed(bits, now));
  for (const [of, own] of now) PACKED.set(of, own);
  return out;
}

/** The pieces of the packing, each as the stretches of the texts that go into it. */
function bitsOf(texts: readonly TextPiece[]): (readonly Bit[])[] {
  const out: (readonly Bit[])[] = [];
  let bits: Bit[] = [];
  let last = 0;
  texts.forEach((of) => {
    let from = 0;
    const { rows, cuts } = said(of);
    for (const to of rows !== null && beginsPiece(last, rows.first) ? [rows.at, ...cuts] : cuts) {
      if (to > from) bits.push({ of, from, to });
      if (bits.length > 0) out.push(bits);
      bits = [];
      from = to;
    }
    last = rows?.last ?? last;
    if (from < of.length) bits.push({ of, from, to: of.length });
  });
  if (bits.length > 0) out.push(bits);
  return out;
}

/** The text round the rows as pieces of their own, the same while the text is. */
const ROUND = new WeakMap<TextPiece, readonly TextPiece[]>();
function roundPiece(text: string, beside: TextPiece): TextPiece {
  const known = ROUND.get(beside) ?? [];
  const had = known.find((e) => e.text === text) ?? new TextPiece(text);
  ROUND.set(beside, [had, ...known.filter((e) => e !== had)].slice(0, 4));
  return had;
}

export function piecedData(p: Pieced, encoding: XmlEncoding): PartData {
  const [first, last] = [p.pieces[0], p.pieces.at(-1)];
  const bytes = later(() => encodeXmlText(joined(p), encoding));
  if (encoding.form !== "utf-8" || encoding.bom || first === undefined || last === undefined) return wholeData(bytes());
  const texts = [roundPiece(p.head, first), ...p.pieces, roundPiece(p.tail, last)];
  const length = texts.reduce((n, t) => n + said(t).size, 0);
  if (length < LONG_SHEET || texts.every((t) => said(t).rows === null)) return wholeData(bytes());
  const all = later((): Packed => {
    const stretches = stretchesOf(texts);
    return {
      stretches: [...stretches.map((s) => s.packed), LAST_BLOCK],
      compressedSize: stretches.reduce((n, s) => n + s.packed.length, LAST_BLOCK.length),
      crc: stretches.reduce((crc, s) => crcOfBoth(crc, s.crc, s.size), 0),
    };
  });
  return {
    length,
    isProven: true,
    get bytes() {
      return bytes();
    },
    get packed() {
      return all();
    },
    packAhead: () => packedAhead(texts),
  };
}
