// A long part packed in pieces, each by itself, one deflate stream together: a write that changed a line of it packs the
// piece the line is in and takes the others as they were packed the last time, where packing a body of 700 pages whole
// takes a tenth of a second at every write. Where a piece ends hangs on the words there and on nothing else, so the same
// bytes are always packed to the same bytes, whatever was written before.
import { Buffer } from "node:buffer";
import { constants, deflateRawSync } from "node:zlib";

/** From this many bytes on a part is packed in pieces. */
export const LONG: number = 1 << 20;
/** What a piece can end with, a paragraph or a sheet's row, and about how many of them it has. */
const ENDS: readonly Buffer[] = ["</w:p>", "</row>"].map((x) => Buffer.from(x));
const EVERY = 256;
/** So many bytes before an end say whether a piece ends there. */
export const SAYING = 24;

interface Piece {
  readonly from: number;
  readonly to: number;
  readonly packed: Uint8Array;
}
/** The pieces of each part's bytes, for as long as something holds these. */
const PACKED = new WeakMap<Uint8Array, readonly Piece[]>();

const viewOf = (bytes: Uint8Array): Buffer => Buffer.from(bytes.buffer, bytes.byteOffset, bytes.length);

/** Whether a piece ends with the end tag at `i` of the part's bytes, or of as many of them as say so. */
export function endsPiece(bytes: Uint8Array, i: number): boolean {
  let hash = 0x811c9dc5;
  for (let k = Math.max(0, i - SAYING); k < i; k++) hash = Math.imul(hash ^ (bytes[k] ?? 0), 0x01000193);
  return ((hash >>> 8) & 0xffff) % EVERY === 0;
}

function endsIn(bytes: Buffer): number[] {
  const end = ENDS.find((x) => bytes.includes(x));
  const out: number[] = [];
  for (let i = end === undefined ? -1 : bytes.indexOf(end); i >= 0 && end !== undefined; i = bytes.indexOf(end, i + end.length)) {
    if (endsPiece(bytes, i)) out.push(i + end.length);
  }
  return out.at(-1) === bytes.length ? out : [...out, bytes.length];
}

export const packedPiece = (bytes: Uint8Array): Uint8Array => deflateRawSync(bytes, { level: 6, finishFlush: constants.Z_FULL_FLUSH });
/** The last block of the stream, empty. */
export const LAST_BLOCK: Uint8Array = Uint8Array.of(0x03, 0x00);

/** `data` packed; `before`: the bytes the part had when it was written last, whose pieces serve again. */
export function deflated(data: Uint8Array, before: Uint8Array | null): Uint8Array {
  if (data.length < LONG) return deflateRawSync(data, { level: 6 });
  const bytes = viewOf(data);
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
