// OLE2 compound files ([MS-CFB]), read only far enough to name a refusal: Office wraps an encrypted package in one,
// with an EncryptionInfo stream beside the encrypted bytes ([MS-OFFCRYPTO] 2.3.4), and .xls and .ppt are ones.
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
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const shift = view.getUint16(0x1e, true);
  if (shift !== 9 && shift !== 12) return false;
  const size = 1 << shift;
  const sectorAt = (sid: number): number => {
    const at = (sid + 1) * size;
    return sid < END_OF_CHAIN - 16 && at + size <= bytes.length ? at : -1;
  };
  const fat = fatSectors(view, shift, sectorAt, meter);
  const next = (sid: number): number => {
    const at = sectorAt(fat[Math.floor(sid / (size / 4))] ?? END_OF_CHAIN);
    return at < 0 ? END_OF_CHAIN : view.getUint32(at + 4 * (sid % (size / 4)), true);
  };
  const seen = new Set<number>();
  for (let sid = view.getUint32(0x30, true); !seen.has(sid); sid = next(sid)) {
    const at = sectorAt(sid);
    if (at < 0) return false;
    seen.add(sid);
    for (let e = at; e < at + size; e += ENTRY) {
      meter.units += ENTRY;
      const length = view.getUint16(e + 0x40, true);
      if (view.getUint8(e + 0x42) !== STREAM || length < 2 || length > 64) continue;
      let name = "";
      for (let i = 0; i < length - 2; i += 2)
        name += String.fromCharCode(view.getUint16(e + i, true));
      if (streams.has(name)) return true;
    }
  }
  return false;
}
