// CRC-32 as ZIP uses it (IEEE 802.3, reflected, polynomial 0xEDB88320).
import { crc32 as sum } from "node:zlib";
import type { WorkMeter } from "../xml/meter.ts";

export function crc32(bytes: Uint8Array, meter?: WorkMeter): number {
  if (meter !== undefined) meter.units += bytes.length;
  return sum(bytes);
}
