// CRC-32 as ZIP uses it (IEEE 802.3, reflected, polynomial 0xEDB88320).
import type { WorkMeter } from "../xml/meter.ts";

const TABLE = new Int32Array(256);
for (let n = 0; n < 256; n++) {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  TABLE[n] = c;
}

export function crc32(bytes: Uint8Array, meter?: WorkMeter): number {
  let c = -1;
  for (let i = 0; i < bytes.length; i++) c = TABLE[(c ^ bytes[i]!) & 0xff]! ^ (c >>> 8);
  if (meter !== undefined) meter.units += bytes.length;
  return ~c >>> 0;
}
