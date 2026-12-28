// A part packed for the archive. A long Word part is packed in pieces, cut at the ends of paragraphs that what stands
// before them picks, so a change in it leaves nearly all the others as they were, and those are not packed again. What a
// part is packed as depends on its bytes alone.
import { createHash } from "node:crypto";
import { constants, deflateRawSync } from "node:zlib";
import { emptiedToo } from "@agentic-office/contracts/marks";

/** A piece is at least so long, and a part not much longer is packed whole. */
const PIECE = 1 << 17;
const END = Buffer.from("</w:p>");
/** So many bytes before a paragraph's end pick it, one in PICKED. */
const BEFORE = 64;
const PICKED = 16;

/** The packed pieces asked for last, by the hash of what they hold and what stands before it, of at most twice so many bytes. */
const HELD = 1 << 23;
let late = new Map<string, Uint8Array>();
let early = new Map<string, Uint8Array>();
let held = 0;
emptiedToo(() => ([early, late, held] = [new Map(), new Map(), 0]));

/** What an unpacker still has of the bytes before a piece, which the piece may refer back to. */
const WINDOW = 1 << 15;

/** The bytes [from, to) of a part as they go on from those before them, more bytes to follow. */
function packedPiece(data: Buffer, from: number, to: number): Uint8Array {
  const before = Math.max(0, from - WINDOW);
  const key = createHash("sha256").update(data.subarray(before, to)).update(`${to - from}`).digest("latin1");
  const had = late.get(key);
  if (had !== undefined) return had;
  const packed = early.get(key) ?? deflateRawSync(data.subarray(from, to), { level: 6, finishFlush: constants.Z_SYNC_FLUSH, ...dictionary(data, before, from) });
  if (held > HELD) [early, late, held] = [late, new Map(), 0];
  late.set(key, packed);
  held += packed.length;
  return packed;
}
const dictionary = (data: Buffer, before: number, from: number): { readonly dictionary?: Buffer } => (before < from ? { dictionary: data.subarray(before, from) } : {});

/** Where the pieces of a part end, but the last. */
function cutsOf(data: Buffer): number[] {
  const cuts: number[] = [];
  for (let at = data.indexOf(END, PIECE); at >= 0; ) {
    let sum = 0;
    for (let i = at - BEFORE; i < at; i++) sum = (Math.imul(sum, 31) + (data[i] ?? 0)) >>> 0;
    const cut = (sum >>> 8) % PICKED === 0;
    if (cut) cuts.push(at + END.length);
    at = data.indexOf(END, cut ? at + PIECE : at + END.length);
  }
  return cuts;
}

/** `bytes` as DEFLATE packs them. */
export function deflated(bytes: Uint8Array): Uint8Array {
  const data = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.length);
  const cuts = data.length < 2 * PIECE ? [] : cutsOf(data);
  const last = cuts.at(-1) ?? 0;
  const end = deflateRawSync(data.subarray(last), { level: 6, ...dictionary(data, Math.max(0, last - WINDOW), last) });
  return cuts.length === 0 ? end : Buffer.concat([...cuts.map((to, k) => packedPiece(data, cuts[k - 1] ?? 0, to)), end]);
}
