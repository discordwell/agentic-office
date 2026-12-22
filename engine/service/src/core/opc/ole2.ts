// OLE2 compound files ([MS-CFB]): their directory and their streams. Office wraps an encrypted package in one, with an
// EncryptionInfo stream beside the encrypted bytes ([MS-OFFCRYPTO] 2.3.4), and .doc, .xls and .ppt are ones.
import type { WorkMeter } from "../xml/meter.ts";

const SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const END_OF_CHAIN = 0xfffffffe;
const HEADER_DIFAT = 109;
const ENTRY = 128;
const STREAM = 2;

export function isCompoundFile(bytes: Uint8Array): boolean {
  return bytes.length >= 512 && SIGNATURE.every((b, i) => bytes[i] === b);
}

/** The FAT sector locations: the header's 109, then the DIFAT chain, each of whose sectors ends in the next one. */
function fatSectors(
  view: DataView,
  shift: number,
  sectorAt: (sid: number) => number,
  meter: WorkMeter,
): number[] {
  const count = view.getUint32(0x2c, true);
  const out: number[] = [];
  for (let i = 0; i < HEADER_DIFAT && out.length < count; i++)
    out.push(view.getUint32(0x4c + 4 * i, true));
  const perSector = (1 << shift) / 4 - 1;
  const seen = new Set<number>();
  for (let sid = view.getUint32(0x44, true); out.length < count && !seen.has(sid);) {
    const at = sectorAt(sid);
    if (at < 0) break;
    seen.add(sid);
    for (let i = 0; i < perSector && out.length < count; i++)
      out.push(view.getUint32(at + 4 * i, true));
    meter.units += perSector;
    sid = view.getUint32(at + 4 * perSector, true);
  }
  return out;
}

/**
 * True when the directory holds a stream named EncryptionInfo. A directory that cannot be followed holds none, so
 * a damaged file is named a binary file, never an encrypted one.
 */
export function holdsEncryptionInfo(bytes: Uint8Array, meter: WorkMeter): boolean {
  return holdsStream(bytes, ENCRYPTION_INFO, meter);
}

const ENCRYPTION_INFO: ReadonlySet<string> = new Set(["EncryptionInfo"]);
/** A .ppt names its stream "PowerPoint Document", and PowerPoint 4.0's "PP40". */
export const PRESENTATION_STREAMS: ReadonlySet<string> = new Set(["PowerPoint Document", "PP40"]);

/** True when the directory holds a stream of one of these names. */
export function holdsStream(
  bytes: Uint8Array,
  streams: ReadonlySet<string>,
  meter: WorkMeter,
): boolean {
  const s = sectorsOf(bytes, meter);
  if (s === null) return false;
  for (const e of entriesOf(s, meter)) if (e.type === STREAM && streams.has(e.name)) return true;
  return false;
}

/** The file's sectors: where each lies, and the one that follows it in its chain. */
interface Sectors {
  readonly view: DataView;
  readonly size: number;
  /** -1 for a sector that is none or lies past the file's end. */
  readonly at: (sid: number) => number;
  readonly next: (sid: number) => number;
}

function sectorsOf(bytes: Uint8Array, meter: WorkMeter): Sectors | null {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const shift = view.getUint16(0x1e, true);
  if (shift !== 9 && shift !== 12) return null;
  const size = 1 << shift;
  const at = (sid: number): number => {
    const from = (sid + 1) * size;
    return sid < END_OF_CHAIN - 16 && from + size <= bytes.length ? from : -1;
  };
  const fat = fatSectors(view, shift, at, meter);
  const next = (sid: number): number => {
    const table = at(fat[Math.floor(sid / (size / 4))] ?? END_OF_CHAIN);
    return table < 0 ? END_OF_CHAIN : view.getUint32(table + 4 * (sid % (size / 4)), true);
  };
  return { view, size, at, next };
}

/** Where each sector of a chain lies, up to its end, a sector that is none, or one it has passed. */
function* chain(s: Sectors, first: number): Generator<number> {
  const seen = new Set<number>();
  for (let sid = first; !seen.has(sid); sid = s.next(sid)) {
    const at = s.at(sid);
    if (at < 0) return;
    seen.add(sid);
    yield at;
  }
}

/** One entry of the directory; `left`, `right` and `child` are entries' numbers. */
interface Entry {
  readonly name: string;
  readonly type: number;
  readonly left: number;
  readonly right: number;
  readonly child: number;
  readonly first: number;
  readonly length: number;
}

/** The directory's entries in order, an unused one too, so that an entry's number is its place. */
function* entriesOf(s: Sectors, meter: WorkMeter): Generator<Entry> {
  const { view } = s;
  for (const at of chain(s, view.getUint32(0x30, true)))
    for (let e = at; e < at + s.size; e += ENTRY) {
      meter.units += ENTRY;
      const length = view.getUint16(e + 0x40, true);
      let name = "";
      for (let i = 0; length <= 64 && i < length - 2; i += 2)
        name += String.fromCharCode(view.getUint16(e + i, true));
      yield {
        name,
        type: view.getUint8(e + 0x42),
        left: view.getUint32(e + 0x44, true),
        right: view.getUint32(e + 0x48, true),
        child: view.getUint32(e + 0x4c, true),
        first: view.getUint32(e + 0x74, true),
        length: view.getUint32(e + 0x78, true),
      };
    }
}

/** An OLE2 file's streams: those at its top, by name, and the name of every entry at any depth. */
export interface CompoundFile {
  /** A stream that stands at the file's top, not one of a file embedded in it; null where there is none. */
  stream(name: string): Uint8Array | null;
  readonly names: ReadonlySet<string>;
}

const MINI = 64;

/** The file's streams, or null for a file that is none or whose sectors do not read. */
export function compoundFile(bytes: Uint8Array, meter: WorkMeter): CompoundFile | null {
  const s = isCompoundFile(bytes) ? sectorsOf(bytes, meter) : null;
  if (s === null) return null;
  const entries = [...entriesOf(s, meter)];
  const root = entries[0];
  if (root === undefined) return null;
  const top = new Map<string, Entry>();
  const seen = new Set<number>();
  const left = [root.child];
  for (let n = left.pop(); n !== undefined; n = left.pop()) {
    const e = entries[n];
    if (e === undefined || seen.has(n)) continue;
    seen.add(n);
    if (e.type === STREAM) top.set(e.name, e);
    left.push(e.left, e.right);
  }
  const whole = (first: number, length: number): Uint8Array => {
    const out = new Uint8Array(Math.min(length, bytes.length));
    let n = 0;
    for (const at of chain(s, first)) {
      if (n >= out.length) break;
      out.set(bytes.subarray(at, at + Math.min(s.size, out.length - n)), n);
      n += s.size;
    }
    meter.units += out.length;
    return out.subarray(0, Math.min(n, out.length));
  };
  // A stream shorter than the cutoff lies in the root's own stream, in small sectors with a table of their own.
  const small = (): { readonly data: Uint8Array; readonly table: DataView } => {
    const table = whole(s.view.getUint32(0x3c, true), s.view.getUint32(0x40, true) * s.size);
    return { data: whole(root.first, root.length), table: new DataView(table.buffer, table.byteOffset, table.byteLength) };
  };
  let mini: ReturnType<typeof small> | null = null;
  const fromSmall = (first: number, length: number): Uint8Array => {
    mini ??= small();
    const { data, table } = mini;
    const out = new Uint8Array(length);
    let n = 0;
    for (let sid = first; n < length && (sid + 1) * MINI <= data.length + MINI - 1; n += MINI) {
      out.set(data.subarray(sid * MINI, sid * MINI + Math.min(MINI, length - n)), n);
      sid = 4 * sid + 4 <= table.byteLength ? table.getUint32(4 * sid, true) : END_OF_CHAIN;
    }
    return out.subarray(0, Math.min(n, length));
  };
  const cutoff = s.view.getUint32(0x38, true);
  return {
    names: new Set(entries.map((e) => e.name)),
    stream(name) {
      const e = top.get(name);
      if (e === undefined) return null;
      return e.length < cutoff ? fromSmall(e.first, e.length) : whole(e.first, e.length);
    },
  };
}
