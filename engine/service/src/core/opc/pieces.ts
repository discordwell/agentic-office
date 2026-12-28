// A long part packed in pieces, one deflate stream together: a write that changed a line of it packs the piece the line is
// in and takes the others as they were packed before, where packing a body of 700 pages whole takes a tenth of a second
// at every write. Where a piece ends hangs on the words there and on nothing else, or in a sheet on the numbers of the
// rows there, and what it is packed as on its own bytes and, but in a sheet, those just before it, so the same bytes are
// always packed to the same bytes, whatever was written before.
import { Buffer } from "node:buffer";
import { createHash } from "node:crypto";
import { promisify } from "node:util";
import { constants, deflateRaw, deflateRawSync, inflateRaw, inflateRawSync } from "node:zlib";
import { emptiedToo } from "@agentic-office/contracts/marks";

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
/** So many bytes before a piece an unpacker still has, and the piece may refer back to them. */
const WINDOW = 1 << 15;

/** The packed pieces asked for last, by the hash of what they were packed from, of so many bytes or at most twice that. */
const HELD = 1 << 23;
let late = new Map<string, Uint8Array>();
let early = new Map<string, Uint8Array>();
let held = 0;
emptiedToo(() => ([early, late, held] = [new Map(), new Map(), 0]));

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

function endsIn(bytes: Buffer, isSheet: boolean): number[] {
  const out = isSheet ? rowsIn(bytes) : paragraphsIn(bytes);
  return out.at(-1) === bytes.length ? out : [...out, bytes.length];
}

/** The last block of the stream, empty. */
export const LAST_BLOCK: Uint8Array = Uint8Array.of(0x03, 0x00);

/** The bytes [from, to) packed as they go on from the `window` bytes before them, with more to follow. */
function packed(bytes: Buffer, from: number, to: number, window: number): Uint8Array {
  const before = Math.max(0, from - window);
  const key = createHash("sha256").update(bytes.subarray(before, to)).update(`${to - from}`).digest("latin1");
  const had = late.get(key);
  if (had !== undefined) return had;
  const piece = early.get(key) ?? packedPiece(bytes.subarray(from, to), bytes.subarray(before, from));
  if (held > HELD) [early, late, held] = [late, new Map(), 0];
  late.set(key, piece);
  held += piece.length;
  return piece;
}

const FLUSH = { finishFlush: constants.Z_SYNC_FLUSH };
function proven(piece: Uint8Array, out: Uint8Array, own: Uint8Array): Uint8Array {
  if (Buffer.compare(out, own) !== 0) throw new Error("a packed piece of a part does not unpack to its bytes");
  return piece;
}

/** The bytes packed as they go on from those `before` them, and unpacked again once to see that they come out. */
export function packedPiece(own: Uint8Array, before: Uint8Array | null = null): Uint8Array {
  const flush = { ...FLUSH, ...(before === null || before.length === 0 ? {} : { dictionary: before }) };
  const piece = deflateRawSync(own, { level: 6, ...flush });
  return proven(piece, inflateRawSync(piece, flush), own);
}

const [deflating, inflating] = [promisify(deflateRaw), promisify(inflateRaw)];
/** packedPiece of bytes with none before them, on the platform's own threads. */
export async function packedBeside(own: Uint8Array): Promise<Uint8Array> {
  const piece = await deflating(own, { level: 6, ...FLUSH });
  return proven(piece, await inflating(piece, FLUSH), own);
}

/** Whether these bytes are packed in pieces. */
export const isInPieces = (bytes: Uint8Array): boolean => bytes.length >= LONG || (bytes.length >= LONG_SHEET && viewOf(bytes).includes(ROW));

export function deflated(data: Uint8Array): Uint8Array {
  if (!isInPieces(data)) return deflateRawSync(data, { level: 6 });
  const bytes = viewOf(data);
  const isSheet = bytes.includes(ROW);
  let from = 0;
  const pieces = endsIn(bytes, isSheet).map((to) => {
    const piece = packed(bytes, from, to, isSheet ? 0 : WINDOW);
    from = to;
    return piece;
  });
  return Buffer.concat([...pieces, LAST_BLOCK]);
}
