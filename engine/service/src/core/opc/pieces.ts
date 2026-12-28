// A long part packed in pieces, one deflate stream together: a write that changed a line of it packs the piece the line is
// in and takes the others as they were packed before, where packing a body of 700 pages whole takes a tenth of a second
// at every write. Where a piece ends hangs on the words there and on nothing else, and what it is packed as on its own
// bytes and those just before it, so the same bytes are always packed to the same bytes, whatever was written before.
import { Buffer } from "node:buffer";
import { createHash } from "node:crypto";
import { constants, deflateRawSync, inflateRawSync } from "node:zlib";
import { emptiedToo } from "@agentic-office/contracts/marks";

/** From this many bytes on a part is packed in pieces. */
const LONG = 1 << 20;
/** What a piece can end with, a paragraph or a sheet's row, and about how many of them it has. */
const ENDS: readonly Buffer[] = ["</w:p>", "</row>"].map((x) => Buffer.from(x));
const EVERY = 256;
/** So many bytes on each side of an end say whether a piece ends there: the rows of a list may all end in the same words. */
const SAYING = 24;
/** So many bytes before a piece an unpacker still has, and the piece may refer back to them. */
const WINDOW = 1 << 15;

/** The packed pieces asked for last, by the hash of what they were packed from, of so many bytes or at most twice that. */
const HELD = 1 << 23;
let late = new Map<string, Uint8Array>();
let early = new Map<string, Uint8Array>();
let held = 0;
emptiedToo(() => ([early, late, held] = [new Map(), new Map(), 0]));

/** What a long part was packed as, each piece of it unpacked again once to see that it is its bytes. */
const PROVED = new WeakMap<Uint8Array, Uint8Array>();
/** The packed bytes that are known to unpack to `data`; undefined where nobody has seen it. */
export const provedAs = (data: Uint8Array): Uint8Array | undefined => PROVED.get(data);

const viewOf = (bytes: Uint8Array): Buffer => Buffer.from(bytes.buffer, bytes.byteOffset, bytes.length);

function endsIn(bytes: Buffer): number[] {
  const end = ENDS.find((x) => bytes.includes(x));
  const out: number[] = [];
  for (let i = end === undefined ? -1 : bytes.indexOf(end); i >= 0 && end !== undefined; i = bytes.indexOf(end, i + end.length)) {
    let hash = 0x811c9dc5;
    for (let k = Math.max(0, i - SAYING); k < Math.min(bytes.length, i + end.length + SAYING); k++) hash = Math.imul(hash ^ (bytes[k] ?? 0), 0x01000193);
    if (((hash >>> 8) & 0xffff) % EVERY === 0) out.push(i + end.length);
  }
  return out.at(-1) === bytes.length ? out : [...out, bytes.length];
}

/** The bytes [from, to) packed as they go on from those before them, with more to follow. */
function packed(bytes: Buffer, from: number, to: number): Uint8Array {
  const before = Math.max(0, from - WINDOW);
  const key = createHash("sha256").update(bytes.subarray(before, to)).update(`${to - from}`).digest("latin1");
  const had = late.get(key);
  if (had !== undefined) return had;
  const piece = early.get(key) ?? packedAnew(bytes.subarray(from, to), bytes.subarray(before, from));
  if (held > HELD) [early, late, held] = [late, new Map(), 0];
  late.set(key, piece);
  held += piece.length;
  return piece;
}

function packedAnew(own: Buffer, before: Buffer): Uint8Array {
  const flush = { finishFlush: constants.Z_SYNC_FLUSH, ...(before.length === 0 ? {} : { dictionary: before }) };
  const piece = deflateRawSync(own, { level: 6, ...flush });
  if (!inflateRawSync(piece, flush).equals(own)) throw new Error("a packed piece of a part does not unpack to its bytes");
  return piece;
}

export function deflated(data: Uint8Array): Uint8Array {
  if (data.length < LONG) return deflateRawSync(data, { level: 6 });
  const bytes = viewOf(data);
  let from = 0;
  const pieces = endsIn(bytes).map((to) => {
    const piece = packed(bytes, from, to);
    from = to;
    return piece;
  });
  // The last block of the stream, empty.
  const all = Buffer.concat([...pieces, Uint8Array.of(0x03, 0x00)]);
  PROVED.set(data, all);
  return all;
}
