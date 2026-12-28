// The container writer. An untouched entry is copied as its raw local record, compressed bytes and data
// descriptor included, and its central record changes only in its local header offset. A rewritten
// entry keeps the method, flags, times and extra fields of the entry it replaces.
import { encodeUtf8 } from "../xml/codec.ts";
import type { WorkMeter } from "../xml/meter.ts";
import { crc32 } from "./crc32.ts";
import { DEFAULT_LIMITS } from "./limits.ts";
import type { PartData } from "./part-data.ts";
import { ZIP64_EXTRA, type ZipEntry } from "./zip-read.ts";

export type WriteEntry =
  | { readonly kind: "copy"; readonly entry: ZipEntry }
  | {
      readonly kind: "data";
      readonly name: string;
      readonly data: PartData;
      /** The entry this one replaces, or null for a new entry. */
      readonly like: ZipEntry | null;
    };

/** 1980-01-01 00:00, the earliest DOS date, for a new entry: the core reads no clock. */
const DOS_DATE = 0x0021;

/** A copy. Never slice(): on a Node Buffer it is a view, and the writer would patch the caller's input. */
function copy(bytes: Uint8Array): Uint8Array {
  return new Uint8Array(bytes);
}

function u16(bytes: Uint8Array, at: number): number {
  return bytes[at]! | (bytes[at + 1]! << 8);
}

function put16(bytes: Uint8Array, at: number, value: number): void {
  bytes[at] = value & 0xff;
  bytes[at + 1] = (value >>> 8) & 0xff;
}

function put32(bytes: Uint8Array, at: number, value: number): void {
  put16(bytes, at, value & 0xffff);
  put16(bytes, at + 2, value >>> 16);
}

/** A local header's extra fields but its ZIP64 sizes, which are those of the data the entry held. */
function sizeless(extra: Uint8Array): Uint8Array {
  const kept: number[] = [];
  let p = 0;
  for (; p + 4 <= extra.length; p += 4 + u16(extra, p + 2)) if (u16(extra, p) !== ZIP64_EXTRA) kept.push(...extra.subarray(p, p + 4 + u16(extra, p + 2)));
  return Uint8Array.from([...kept, ...extra.subarray(p)]);
}

const PACKED = /\.(?:png|jpe?g|gif)$/iu;

function rewrite(
  w: Extract<WriteEntry, { kind: "data" }>,
  meter: WorkMeter | undefined,
): {
  readonly local: Uint8Array;
  readonly central: Uint8Array;
} {
  const like = w.like;
  // A picture's file is packed already: to pack it again takes long and saves nothing.
  const packed = (like?.method ?? (PACKED.test(w.name) ? 0 : 8)) === 8 ? w.data.packed : null;
  // A picture of one colour packs so small that a reader takes it for a trap: a new part goes in as it is then.
  const stored = packed === null || (like === null && w.data.length > packed.compressedSize * DEFAULT_LIMITS.maxRatio);
  const [method, stretches] = stored ? [like?.method ?? 0, [w.data.bytes]] : [8, packed.stretches];
  const compressedSize = stored ? w.data.length : packed.compressedSize;
  const crc = packed === null ? crc32(w.data.bytes) : packed.crc;
  if (meter !== undefined) meter.units += 2 * w.data.length;
  const name =
    like === null ? encodeUtf8(w.name) : like.record.subarray(30, 30 + u16(like.record, 26));
  const extra =
    like === null
      ? new Uint8Array(0)
      : sizeless(like.record.subarray(30 + name.length, 30 + name.length + u16(like.record, 28)));
  const flags = like === null ? (name.length === w.name.length ? 0 : 0x0800) : like.flags & ~0x0008;
  const local = new Uint8Array(30 + name.length + extra.length + compressedSize);
  put32(local, 0, 0x04034b50);
  put16(local, 4, like === null ? 20 : u16(like.record, 4));
  put16(local, 6, flags);
  put16(local, 8, method);
  put16(local, 10, like === null ? 0 : u16(like.record, 10));
  put16(local, 12, like === null ? DOS_DATE : u16(like.record, 12));
  put32(local, 14, crc);
  put32(local, 18, compressedSize);
  put32(local, 22, w.data.length);
  put16(local, 26, name.length);
  put16(local, 28, extra.length);
  local.set(name, 30);
  local.set(extra, 30 + name.length);
  let at = 30 + name.length + extra.length;
  for (const x of stretches) {
    local.set(x, at);
    at += x.length;
  }

  let central: Uint8Array;
  if (like === null) {
    central = new Uint8Array(46 + name.length);
    put32(central, 0, 0x02014b50);
    put16(central, 4, 20);
    put16(central, 6, 20);
    put16(central, 12, 0);
    put16(central, 14, DOS_DATE);
    put16(central, 28, name.length);
    central.set(name, 46);
  } else central = copy(like.central);
  put16(central, 8, flags);
  put16(central, 10, method);
  put32(central, 16, crc);
  put32(central, 20, compressedSize);
  put32(central, 24, w.data.length);
  return { local, central };
}

/** Where the entry's local record lay in the source, or Infinity for a new entry, which goes after them all. */
function sourceOffset(w: WriteEntry): number {
  return w.kind === "copy" ? w.entry.offset : (w.like?.offset ?? Infinity);
}

/**
 * The archive: local records in the order the source held them, the central directory in the order of entries,
 * which is the source's own. A writer may order the two differently, and keeping both is what keeps a file
 * byte-identical.
 */
export function writeZip(
  entries: readonly WriteEntry[],
  comment: Uint8Array,
  trailing: Uint8Array,
  meter?: WorkMeter,
): Uint8Array {
  const records = entries.map((w) =>
    w.kind === "copy"
      ? { local: w.entry.record, central: copy(w.entry.central) }
      : rewrite(w, meter),
  );
  const order = entries.map((_, k) => k);
  order.sort((a, b) => sourceOffset(entries[a]!) - sourceOffset(entries[b]!) || a - b);
  let offset = 0;
  for (const k of order) {
    const r = records[k]!;
    put32(r.central, 42, offset);
    offset += r.local.length;
  }
  const cdSize = records.reduce((n, r) => n + r.central.length, 0);
  const out = new Uint8Array(offset + cdSize + 22 + comment.length + trailing.length);
  let at = 0;
  for (const part of [...order.map((k) => records[k]!.local), ...records.map((r) => r.central)]) {
    out.set(part, at);
    at += part.length;
  }
  put32(out, at, 0x06054b50);
  put16(out, at + 8, entries.length);
  put16(out, at + 10, entries.length);
  put32(out, at + 12, cdSize);
  put32(out, at + 16, offset);
  put16(out, at + 20, comment.length);
  out.set(comment, at + 22);
  out.set(trailing, at + 22 + comment.length);
  if (meter !== undefined) meter.units += out.length + entries.length;
  return out;
}
