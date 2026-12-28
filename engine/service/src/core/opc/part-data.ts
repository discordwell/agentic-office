// An edited part's bytes, and as they lie packed in an archive: worked out as they are asked for, and once. A part in
// pieces of text (xml/pieces.ts) is packed to the very bytes pieces.ts packs it to whole, and what came out is kept with
// the text it is of: a write packs what it changed.
import { inflateRawSync } from "node:zlib";
import { later } from "../later.ts";
import { encodeUtf8, encodeXmlText, type XmlEncoding } from "../xml/codec.ts";
import { joined, TextPiece, type Pieced } from "../xml/pieces.ts";
import { crc32, crcOfBoth } from "./crc32.ts";
import { deflated, endsPiece, LAST_BLOCK, LONG, packedPiece, SAYING } from "./pieces.ts";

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

/** `before`: what the part was the last time, which packs this quicker and not otherwise. */
export function wholeData(bytes: Uint8Array, before: PartData | null = null): PartData {
  const packed = later((): Packed => {
    const all = deflated(bytes, before?.bytes ?? null);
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

/** What a text says of the packing: its bytes' number, and after which of its rows a piece ends. */
interface Said {
  /** What stood before it, or null where its first row is long enough to say by itself whether a piece ends with it. */
  readonly after: string | null;
  readonly size: number;
  readonly ends: readonly number[];
}
const SAID = new WeakMap<TextPiece, Said>();
const ROW_END = "</row>";

function said(p: TextPiece, after: string): Said {
  const had = SAID.get(p);
  if (had !== undefined && (had.after === null || had.after === after)) return had;
  const text = p.text;
  const ends: number[] = [];
  const window = new Uint8Array(SAYING);
  for (let i = text.indexOf(ROW_END); i >= 0; i = text.indexOf(ROW_END, i + ROW_END.length)) {
    let isPlain = i >= SAYING;
    for (let k = 0; k < SAYING && isPlain; k++) {
      const c = text.charCodeAt(i - SAYING + k);
      isPlain = c < 0x80;
      window[k] = c;
    }
    const bytes = isPlain ? window : encodeUtf8((after + text.slice(Math.max(0, i - SAYING - 1), i)).slice(-SAYING - 1)).slice(-SAYING);
    if (endsPiece(bytes, bytes.length)) ends.push(i + ROW_END.length);
  }
  const first = text.indexOf(ROW_END);
  const out = { after: first >= 0 && first < SAYING ? after : null, size: Buffer.byteLength(text), ends };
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
function packedAnew(bits: readonly Bit[]): Stretch {
  const bytes = encodeUtf8(bits.map((b) => b.of.source.slice(b.of.from + b.from, b.of.from + b.to)).join(""));
  const out = packedPiece(bytes);
  if (Buffer.compare(inflateRawSync(Buffer.concat([out, LAST_BLOCK])), bytes) !== 0) throw new Error("a part does not come out of the archive as it went in");
  return { bits, size: bytes.length, crc: crc32(bytes), packed: out };
}

function stretchesOf(texts: readonly TextPiece[], ends: readonly Said[]): Stretch[] {
  const now = new Map<TextPiece, Stretch[]>();
  const out: Stretch[] = [];
  let bits: Bit[] = [];
  texts.forEach((of, k) => {
    let from = 0;
    for (const to of ends[k]?.ends ?? []) {
      out.push(packed([...bits, { of, from, to }], now));
      bits = [];
      from = to;
    }
    if (from < of.length) bits.push({ of, from, to: of.length });
  });
  if (bits.length > 0) out.push(packed(bits, now));
  for (const [of, own] of now) PACKED.set(of, own);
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
  let after = "";
  const each = texts.map((t) => {
    const s = said(t, after);
    after = (t.length < SAYING ? after : "") + t.source.slice(Math.max(t.from, t.to - SAYING - 1), t.to);
    return s;
  });
  const length = each.reduce((n, s) => n + s.size, 0);
  if (length < LONG) return wholeData(bytes());
  const all = later((): Packed => {
    const stretches = stretchesOf(texts, each);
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
  };
}
