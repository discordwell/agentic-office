// How much there is to read in an office file, told from its directory alone: nothing is unpacked for it.
import { workMeter } from "../xml/meter.ts";
import { DEFAULT_LIMITS } from "./limits.ts";
import { readZip } from "./zip-read.ts";

/** The bytes of a package's XML, unpacked; null for a file that is no archive ao reads. */
export function xmlSize(bytes: Uint8Array): number | null {
  const read = readZip(bytes, DEFAULT_LIMITS, workMeter());
  return read.ok ? read.archive.entries.reduce((sum, e) => sum + (/\.(?:xml|rels)$/iu.test(e.name) ? e.size : 0), 0) : null;
}
