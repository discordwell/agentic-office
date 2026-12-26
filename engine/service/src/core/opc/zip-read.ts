// The container reader (because untouched entries are copied as raw compressed bytes). It reads the central
// directory, refuses every shape a safe unzip refuses, and keeps each entry's local record exactly as it lies in
// the archive. Nothing is inflated here, so a refusal on names or sizes costs only the directory.
import type { OpenLimits, PackageRefusal } from "@agentic-office/contracts";
import { decodeUtf8 } from "../xml/codec.ts";
import type { WorkMeter } from "../xml/meter.ts";
import { itemNameProblem, partKey } from "./part-name.ts";

export interface ZipEntry {
  /** The item name, decoded. */
  readonly name: string;
  readonly method: 0 | 8;
  readonly flags: number;
  readonly crc: number;
  readonly compressedSize: number;
  readonly size: number;
  /** The entry's local record as it lies in the archive: header, compressed data, data descriptor. */
  readonly record: Uint8Array;
  /** Where the compressed data starts in record. */
  readonly dataStart: number;
  /** The entry's central directory record. Save rewrites only its local header offset. */
  readonly central: Uint8Array;
  /** Where the local record starts in the archive. A save writes local records in this order. */
  readonly offset: number;
  /** An empty folder entry: no part, carried through a save as it was. */
  readonly folder: boolean;
}
export interface ZipArchive {
  /** In central directory order. */
  readonly entries: readonly ZipEntry[];
  readonly comment: Uint8Array;
  /** Bytes after the end record and its comment, kept so that a save gives them back. */
  readonly trailing: Uint8Array;
}
export type ZipResult =
  | { readonly ok: true; readonly archive: ZipArchive }
  | { readonly ok: false; readonly refusal: PackageRefusal };

const SIG_LOCAL = 0x04034b50;
const SIG_CENTRAL = 0x02014b50;
const SIG_END = 0x06054b50;
const SIG_END64_LOCATOR = 0x07064b50;
const SIG_DESCRIPTOR = 0x08074b50;
export const ZIP64_EXTRA = 0x0001;
/**
 * An entry this small is never refused for its ratio alone: a few kilobytes of one repeated character
 * legitimately deflate past any useful limit, and the size limits already bound what it can cost.
 */
const RATIO_FLOOR = 65536;

interface Central {
  readonly name: string;
  readonly nameBytes: Uint8Array;
  readonly flags: number;
  readonly method: 0 | 8;
  readonly crc: number;
  readonly csize: number;
  readonly usize: number;
  readonly offset: number;
  readonly central: Uint8Array;
}

const refused = (reason: PackageRefusal["reason"], detail: string): ZipResult => ({
  ok: false,
  refusal: { reason, detail },
});

/** The two sizes that a local header's ZIP64 field holds, `size` and `packed`; null where it has no such field. Numbers past 32 bits are none of a file that opens. */
function wideSizes(view: DataView, from: number, length: number): { readonly size: number; readonly packed: number } | null {
  const end = Math.min(from + length, view.byteLength);
  for (let p = from; p + 4 <= end; p += 4 + view.getUint16(p + 2, true))
    if (view.getUint16(p, true) === ZIP64_EXTRA && view.getUint16(p + 2, true) >= 16 && p + 20 <= end)
      return { size: Number(view.getBigUint64(p + 4, true)), packed: Number(view.getBigUint64(p + 12, true)) };
  return null;
}

function latin1(bytes: Uint8Array): string {
  return String.fromCharCode(...bytes);
}

/**
 * The end record: first one whose comment reaches the end of the archive, as every well-behaved writer leaves it.
 * Failing that, one followed by stray bytes, such as a newline, taken only when the directory it names
 * ends where it starts, so that a signature inside the stray bytes is not mistaken for it.
 */
function endRecord(view: DataView, n: number): number {
  const floor = Math.max(0, n - 22 - 0xffff);
  for (let p = n - 22; p >= floor; p--)
    if (view.getUint32(p, true) === SIG_END && p + 22 + view.getUint16(p + 20, true) === n)
      return p;
  for (let p = n - 23; p >= floor; p--)
    if (
      view.getUint32(p, true) === SIG_END &&
      p + 22 + view.getUint16(p + 20, true) < n &&
      view.getUint32(p + 16, true) + view.getUint32(p + 12, true) === p
    )
      return p;
  return -1;
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}

export function readZip(bytes: Uint8Array, limits: OpenLimits, meter: WorkMeter): ZipResult {
  const n = bytes.length;
  if (n < 22) return refused("zip_malformed", "too short to be a ZIP archive");
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = (p: number): number => view.getUint16(p, true);
  const u32 = (p: number): number => view.getUint32(p, true);

  const end = endRecord(view, n);
  meter.units += end === -1 ? 2 * Math.min(n, 0xffff + 22) : n - end;
  if (end === -1) return refused("zip_malformed", "no end of central directory record");
  if (end >= 20 && u32(end - 20) === SIG_END64_LOCATOR)
    return refused("zip64_unsupported", "the archive has a ZIP64 end of central directory");
  const here = u16(end + 8);
  const total = u16(end + 10);
  const cdSize = u32(end + 12);
  const cdOffset = u32(end + 16);
  if (here === 0xffff || total === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff)
    return refused("zip64_unsupported", "the end record defers to ZIP64");
  if (u16(end + 4) !== 0 || u16(end + 6) !== 0 || here !== total)
    return refused("zip_malformed", "the archive spans more than one disk");
  if (total > limits.maxEntries)
    return refused("too_large", `${total} entries, above the limit of ${limits.maxEntries}`);
  if (cdOffset + cdSize !== end)
    return refused(
      "zip_malformed",
      "the central directory does not end where the end record starts",
    );

  const centrals: Central[] = [];
  let p = cdOffset;
  for (let k = 0; k < total; k++) {
    if (p + 46 > end || u32(p) !== SIG_CENTRAL)
      return refused("zip_malformed", `central directory record ${k + 1} is missing or damaged`);
    const flags = u16(p + 8);
    const method = u16(p + 10);
    const csize = u32(p + 20);
    const usize = u32(p + 24);
    const nameLength = u16(p + 28);
    const extraLength = u16(p + 30);
    const recordEnd = p + 46 + nameLength + extraLength + u16(p + 32);
    if (recordEnd > end)
      return refused("zip_malformed", `central directory record ${k + 1} runs past the directory`);
    const nameBytes = bytes.subarray(p + 46, p + 46 + nameLength);
    const utf8 = decodeUtf8(nameBytes);
    if (utf8 === null && (flags & 0x0800) !== 0)
      return refused("zip_malformed", `entry ${k + 1} has a name that is not UTF-8`);
    const name = utf8 ?? latin1(nameBytes);
    if (
      csize === 0xffffffff ||
      usize === 0xffffffff ||
      u32(p + 42) === 0xffffffff ||
      u16(p + 34) === 0xffff
    )
      return refused("zip64_unsupported", `entry ${JSON.stringify(name)} uses ZIP64`);
    if ((flags & 0x0041) !== 0)
      return refused("zip_malformed", `entry ${JSON.stringify(name)} is encrypted`);
    if (method !== 0 && method !== 8)
      return refused(
        "zip_malformed",
        `entry ${JSON.stringify(name)} uses compression method ${method}, not stored or deflate`,
      );
    if (method === 0 && csize !== usize)
      return refused("zip_malformed", `stored entry ${JSON.stringify(name)} declares two sizes`);
    centrals.push({
      name,
      nameBytes,
      flags,
      method: method === 0 ? 0 : 8,
      crc: u32(p + 16),
      csize,
      usize,
      offset: u32(p + 42),
      central: bytes.subarray(p, recordEnd),
    });
    meter.units += recordEnd - p;
    p = recordEnd;
  }
  if (p !== end)
    return refused("zip_malformed", "the central directory holds bytes after its last record");

  const names = namesProblem(centrals, meter);
  if (names !== null) return { ok: false, refusal: names };
  const sizes = sizesProblem(centrals, n, limits);
  if (sizes !== null) return { ok: false, refusal: sizes };

  const order = centrals.map((_, k) => k).sort((a, b) => centrals[a]!.offset - centrals[b]!.offset);
  const entries: ZipEntry[] = Array.from({ length: centrals.length });
  let at = 0;
  for (const k of order) {
    const c = centrals[k]!;
    const shown = JSON.stringify(c.name);
    if (c.offset < at)
      return refused("zip_malformed", `entry ${shown} overlaps the entry before it`);
    if (c.offset > at)
      return refused("zip_malformed", `bytes ${at} to ${c.offset - 1} belong to no entry`);
    if (at + 30 > cdOffset || u32(at) !== SIG_LOCAL)
      return refused("zip_malformed", `the local header of ${shown} is missing`);
    const localFlags = u16(at + 6);
    const nameLength = u16(at + 26);
    const extraLength = u16(at + 28);
    if (!sameBytes(bytes.subarray(at + 30, at + 30 + nameLength), c.nameBytes))
      return refused("zip_malformed", `the local header of ${shown} names another entry`);
    if (at + 30 + nameLength + extraLength > cdOffset)
      return refused(
        "zip_malformed",
        `the local header of ${shown} runs into the central directory`,
      );
    const descriptor = (localFlags & 0x0008) !== 0;
    if (u16(at + 8) !== c.method || descriptor !== ((c.flags & 0x0008) !== 0))
      return refused("zip_malformed", `the local header of ${shown} disagrees with the directory`);
    // A writer that cannot know an entry's size beforehand keeps room for a ZIP64 one, and the directory then needs none.
    const wide = wideSizes(view, at + 30 + nameLength, extraLength);
    const deferred = wide !== null && u32(at + 18) === 0xffffffff && u32(at + 22) === 0xffffffff;
    const [packed, size] = deferred ? [wide.packed, wide.size] : [u32(at + 18), u32(at + 22)];
    if (!descriptor && (u32(at + 14) !== c.crc || packed !== c.csize || size !== c.usize))
      return refused("zip_malformed", `the local header of ${shown} disagrees with the directory`);
    const dataStart = at + 30 + nameLength + extraLength;
    const dataEnd = dataStart + c.csize;
    let recordEnd = dataEnd;
    if (descriptor) {
      const signed = dataEnd + 4 <= cdOffset && u32(dataEnd) === SIG_DESCRIPTOR;
      const d = signed ? dataEnd + 4 : dataEnd;
      const sizes = (step: 4 | 8): boolean =>
        d + 4 + 2 * step <= cdOffset &&
        u32(d + 4) === c.csize &&
        u32(d + 4 + step) === c.usize &&
        (step === 4 || (u32(d + 8) === 0 && u32(d + 16) === 0));
      const step = wide !== null && sizes(8) ? 8 : 4;
      recordEnd = d + 4 + 2 * step;
      if (!sizes(step) || u32(d) !== c.crc)
        return refused(
          "zip_malformed",
          `the data descriptor of ${shown} disagrees with the directory`,
        );
    }
    if (recordEnd > cdOffset)
      return refused("zip_malformed", `entry ${shown} runs into the central directory`);
    entries[k] = {
      name: c.name,
      method: c.method,
      flags: c.flags,
      crc: c.crc,
      compressedSize: c.csize,
      size: c.usize,
      record: bytes.subarray(at, recordEnd),
      dataStart: dataStart - at,
      central: c.central,
      offset: at,
      folder: c.name.endsWith("/"),
    };
    meter.units += dataStart - at + (recordEnd - dataEnd);
    at = recordEnd;
  }
  if (at !== cdOffset)
    return refused("zip_malformed", `bytes ${at} to ${cdOffset - 1} belong to no entry`);
  const commentEnd = end + 22 + u16(end + 20);
  return {
    ok: true,
    archive: {
      entries,
      comment: bytes.subarray(end + 22, commentEnd),
      trailing: bytes.subarray(commentEnd),
    },
  };
}

/**
 * Safe unzip on names: no traversal, no folder entry that holds data, and no two entries that one part name covers.
 * An empty folder entry is carried, not refused: real files hold them, it can hide nothing, and refusing it would
 * refuse the file.
 */
function twiceCalled(centrals: readonly Central[]): string {
  const [first = "", ...more] = [...Map.groupBy(centrals, (c) => c.name)].flatMap(([name, all]) => (all.length > 1 ? [name] : []));
  return `two entries are both called ${JSON.stringify(first)}${more.length === 0 ? "" : `, and ${more.length} more name${more.length === 1 ? " stands" : "s stand"} there twice`}`;
}

function namesProblem(centrals: readonly Central[], meter: WorkMeter): PackageRefusal | null {
  const keys = new Map<string, string>();
  for (const c of centrals) {
    const folder = c.name.endsWith("/");
    if (folder && c.usize > 0)
      return {
        reason: "folder_entry",
        detail: `entry ${JSON.stringify(c.name)} is a folder that holds ${c.usize} bytes`,
      };
    const problem = itemNameProblem(folder ? c.name.slice(0, -1) : c.name);
    if (problem !== null) return problem;
    const key = partKey(c.name);
    const other = keys.get(key);
    if (other !== undefined)
      return {
        reason: "duplicate_part_name",
        detail: other === c.name ? twiceCalled(centrals) : `entries ${JSON.stringify(other)} and ${JSON.stringify(c.name)} are one part`,
      };
    keys.set(key, c.name);
  }
  for (const c of centrals) {
    const key = partKey(c.name);
    for (let slash = key.indexOf("/", 1); slash !== -1; slash = key.indexOf("/", slash + 1)) {
      meter.units++;
      const folder = keys.get(key.slice(0, slash));
      if (folder !== undefined)
        return {
          reason: "duplicate_part_name",
          detail: `entry ${JSON.stringify(folder)} is also a folder of ${JSON.stringify(c.name)}`,
        };
    }
  }
  return null;
}

/** Declared sizes against the limits, before anything is inflated. Inflating checks them again. */
function sizesProblem(
  centrals: readonly Central[],
  archive: number,
  limits: OpenLimits,
): PackageRefusal | null {
  let total = 0;
  for (const c of centrals) {
    const shown = JSON.stringify(c.name);
    if (c.usize > limits.maxPartBytes)
      return {
        reason: "too_large",
        detail: `entry ${shown} declares ${c.usize} bytes, above the limit of ${limits.maxPartBytes}`,
      };
    if (c.method === 8 && c.usize > RATIO_FLOOR && c.usize > limits.maxRatio * c.csize)
      return {
        reason: "ratio_exceeded",
        detail: `entry ${shown} declares ${c.usize} bytes from ${c.csize}, above ${limits.maxRatio} to 1`,
      };
    total += c.usize;
  }
  if (total > limits.maxTotalBytes)
    return {
      reason: "too_large",
      detail: `the entries declare ${total} bytes, above the limit of ${limits.maxTotalBytes}`,
    };
  if (total > RATIO_FLOOR && total > limits.maxRatio * archive)
    return {
      reason: "ratio_exceeded",
      detail: `the entries declare ${total} bytes from an archive of ${archive}, above ${limits.maxRatio} to 1`,
    };
  return null;
}
