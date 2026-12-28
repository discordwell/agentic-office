// An entry's bytes, inflated with a bound. Compressed data goes in small steps, so inflating stops one small step
// past the bound: a bomb whose directory lies about its size costs at most the ratio limit times its own size, or, of
// one step, DEFLATE's own.
import { inflateRawSync } from "node:zlib";
import { Inflate, inflateSync } from "fflate";
import type { OpenLimits, PackageRefusal } from "@agentic-office/contracts";
import type { WorkMeter } from "../xml/meter.ts";
import { crc32 } from "./crc32.ts";
import type { ZipEntry } from "./zip-read.ts";

export type EntryBytes =
  | { readonly ok: true; readonly bytes: Uint8Array }
  | { readonly ok: false; readonly refusal: PackageRefusal };

/** DEFLATE cannot expand one input byte past this many output bytes. */
const DEFLATE_MAX_RATIO = 1032;
const MAX_STEP = 16384;
const MIN_STEP = 64;

/**
 * An entry of one step at most, inflated at once into its declared size: a package has hundreds of them, and a stream
 * costs each a window and a buffer of many times its size. null when it is not that size or not valid, for a stream to say.
 */
function inflateSmall(data: Uint8Array, size: number, meter: WorkMeter): Uint8Array | null {
  if (data.length > MAX_STEP) return null;
  try {
    // A byte more than declared shows an entry that goes on past it.
    const bytes = inflateSync(data, { out: new Uint8Array(size + 1) });
    if (bytes.length !== size) return null;
    meter.units += data.length + size;
    return bytes.slice();
  } catch {
    return null;
  }
}

/**
 * An entry inflated at once into its declared size, and not a byte past it; null when it is not that size or not valid,
 * for the bounded stream to say which.
 */
function inflateWhole(data: Uint8Array, size: number, meter: WorkMeter): Uint8Array | null {
  try {
    const bytes = inflateRawSync(data, { maxOutputLength: Math.max(1, size), chunkSize: Math.max(64, size) });
    if (bytes.length !== size) return null;
    meter.units += data.length + size;
    return new Uint8Array(bytes.buffer, bytes.byteOffset, size);
  } catch {
    return null;
  }
}

/** Inflates into size bytes and counts output past them, stopping once the count passes cap. */
function inflateBounded(
  data: Uint8Array,
  size: number,
  cap: number,
  meter: WorkMeter,
): { readonly bytes: Uint8Array; readonly produced: number; readonly valid: boolean } {
  const out = new Uint8Array(size);
  let produced = 0;
  const inflater = new Inflate((chunk) => {
    if (produced + chunk.length <= size) out.set(chunk, produced);
    produced += chunk.length;
  });
  let pos = 0;
  let valid = data.length > 0;
  try {
    while (pos < data.length && produced <= cap) {
      const room = Math.ceil((cap + 1 - produced) / DEFLATE_MAX_RATIO);
      const next = Math.min(data.length, pos + Math.min(MAX_STEP, Math.max(MIN_STEP, room)));
      inflater.push(data.subarray(pos, next), next === data.length);
      pos = next;
    }
  } catch {
    valid = false;
  }
  meter.units += pos + produced;
  return { bytes: out, produced, valid };
}

export function entryBytes(entry: ZipEntry, limits: OpenLimits, meter: WorkMeter): EntryBytes {
  const shown = JSON.stringify(entry.name);
  const data = entry.record.subarray(entry.dataStart, entry.dataStart + entry.compressedSize);
  const refuse = (reason: PackageRefusal["reason"], detail: string): EntryBytes => ({
    ok: false,
    refusal: { reason, detail: `entry ${shown} ${detail}` },
  });
  const within = entry.size <= limits.maxPartBytes && entry.size <= limits.maxRatio * Math.max(1, entry.compressedSize);
  const whole = entry.method === 8 ? (inflateSmall(data, entry.size, meter) ?? (within ? inflateWhole(data, entry.size, meter) : null)) : null;
  let bytes = whole ?? data;
  if (entry.method === 8 && whole === null) {
    const ratioCap = limits.maxRatio * Math.max(1, entry.compressedSize);
    const cap = Math.min(limits.maxPartBytes, Math.max(entry.size, ratioCap));
    const r = inflateBounded(data, entry.size, cap, meter);
    if (r.produced > entry.size) {
      if (r.produced > ratioCap)
        return refuse(
          "ratio_exceeded",
          `inflates past ${limits.maxRatio} to 1 and past its declared size`,
        );
      if (r.produced > limits.maxPartBytes)
        return refuse("too_large", `inflates past the limit of ${limits.maxPartBytes} bytes`);
      return refuse("zip_malformed", `inflates past its declared ${entry.size} bytes`);
    }
    if (!r.valid) return refuse("zip_malformed", "holds a deflate stream that is not valid");
    if (r.produced !== entry.size)
      return refuse(
        "zip_malformed",
        `inflates to ${r.produced} bytes, not its declared ${entry.size}`,
      );
    bytes = r.bytes;
  }
  if (crc32(bytes, meter) !== entry.crc) return refuse("zip_malformed", "fails its CRC-32");
  return { ok: true, bytes };
}
