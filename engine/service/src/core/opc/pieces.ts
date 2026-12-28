// A long part packed in pieces, each by itself, one deflate stream together: a write that changed a line of it packs the
// piece the line is in and takes the others as they were packed the last time, where packing a body of 700 pages whole
// takes a tenth of a second at every write. Where a piece ends hangs on the words there and on nothing else, or in a
// sheet on the numbers of the rows there, so the same bytes are always packed to the same bytes, whatever was written
// before.
import { Buffer } from "node:buffer";
import { constants, deflateRawSync } from "node:zlib";

/** From this many bytes on a part is packed in pieces, and from fewer a sheet, which a caller changes a value at a time. */
const LONG = 1 << 20;
export const LONG_SHEET: number = 1 << 17;
/** What a piece ends with, and about how many of them it has. */
const PARAGRAPH = Buffer.from("</w:p>");
const EVERY = 256;
/** So many bytes on each side of a paragraph's end say whether a piece ends there. */
const SAYING = 24;
/** What a sheet's row begins with: a piece begins with the first row of each so many. */
export const ROW = "<row ";
const ROWS = 128;

interface Piece {
  readonly from: number;
  readonly to: number;
  readonly packed: Uint8Array;
}
/** The pieces of each part's bytes, for as long as something holds these. */
const PACKED = new WeakMap<Uint8Array, readonly Piece[]>();

/** Whether a write packed these bytes in pieces, which the next one can take. */
export const isInPieces = (bytes: Uint8Array): boolean => PACKED.has(bytes);

const viewOf = (bytes: Uint8Array): Buffer => Buffer.from(bytes.buffer, bytes.byteOffset, bytes.length);

const [SPACE, NUMBER, CLOSE] = [0x20, [0x72, 0x3d, 0x22], 0x3e];
/** The number that the row's start tag at `i` says, `code` giving each byte or character of the part; 0 for none. */
export function rowNumber(code: (i: number) => number, i: number): number {
  for (let k = i + ROW.length - 1; ; k++) {
    const c = code(k);
    if (Number.isNaN(c) || c === CLOSE) return 0;
    if (c !== SPACE || NUMBER.some((x, n) => code(k + 1 + n) !== x)) continue;
    let n = 0;
    for (k += 1 + NUMBER.length; code(k) >= 0x30 && code(k) <= 0x39; k++) n = n * 10 + code(k) - 0x30;
    return n;
  }
}
/** Whether a piece begins with row `n`, `last` being the one before it. */
export const beginsPiece = (last: number, n: number): boolean => Math.floor(n / ROWS) > Math.floor(last / ROWS);

function rowsIn(bytes: Buffer): number[] {
  const out: number[] = [];
  let last = 0;
  for (let i = bytes.indexOf(ROW); i >= 0; i = bytes.indexOf(ROW, i + ROW.length)) {
    const n = rowNumber((k) => bytes[k] ?? NaN, i);
    if (beginsPiece(last, n)) out.push(i);
    last = n;
  }
  return out;
}

function paragraphsIn(bytes: Buffer): number[] {
  const out: number[] = [];
  for (let i = bytes.indexOf(PARAGRAPH); i >= 0; i = bytes.indexOf(PARAGRAPH, i + PARAGRAPH.length)) {
    let hash = 0x811c9dc5;
    for (let k = Math.max(0, i - SAYING); k < Math.min(bytes.length, i + PARAGRAPH.length + SAYING); k++) hash = Math.imul(hash ^ (bytes[k] ?? 0), 0x01000193);
    if (((hash >>> 8) & 0xffff) % EVERY === 0) out.push(i + PARAGRAPH.length);
  }
  return out;
}

function endsIn(bytes: Buffer): number[] {
  const out = bytes.includes(ROW) ? rowsIn(bytes) : paragraphsIn(bytes);
  return out.at(-1) === bytes.length ? out : [...out, bytes.length];
}

export const packedPiece = (bytes: Uint8Array): Uint8Array => deflateRawSync(bytes, { level: 6, finishFlush: constants.Z_FULL_FLUSH });
/** The last block of the stream, empty. */
export const LAST_BLOCK: Uint8Array = Uint8Array.of(0x03, 0x00);

/** `data` packed; `before`: the bytes the part had when it was written last, whose pieces serve again. */
export function deflated(data: Uint8Array, before: Uint8Array | null): Uint8Array {
  const bytes = viewOf(data);
  if (data.length < LONG_SHEET || (data.length < LONG && !bytes.includes(ROW))) return deflateRawSync(data, { level: 6 });
  const old = before === null ? [] : (PACKED.get(before) ?? []);
  const was = before === null ? bytes : viewOf(before);
  // By their length: two alike of a length are the same bytes, or not, whatever stands before them.
  const byLength = Map.groupBy(old, (p) => p.to - p.from);
  let from = 0;
  const pieces = endsIn(bytes).map((to): Piece => {
    const own = bytes.subarray(from, to);
    const had = byLength.get(own.length)?.find((p) => was.subarray(p.from, p.to).equals(own));
    const piece = { from, to, packed: had?.packed ?? packedPiece(own) };
    from = to;
    return piece;
  });
  PACKED.set(data, pieces);
  return Buffer.concat([...pieces.map((p) => p.packed), LAST_BLOCK]);
}
