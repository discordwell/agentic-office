// A document written and opened again, as each write of a session checks what it wrote. A part no edit touched is
// copied into the new package as it lay packed in the old, so it is taken as it was read, and so is one whose bytes
// come out of the package as they went in: they were read when the edit was made.
import type { OpenDocument, OpenLimits, OpenResult } from "@agentic-office/contracts";
import { workMeter } from "../xml/meter.ts";
import { entryBytes } from "./inflate.ts";
import { model, openPackage, savedAs, savePackage, type ReadBefore, type Slot } from "./package.ts";
import type { Packed } from "./part-data.ts";
import { partKey, partNameOf } from "./part-name.ts";
import { sameBytes, samePacked } from "./same-part.ts";
import type { ZipEntry } from "./zip-read.ts";

/** Whether the entry of the new package holds what the slot does. */
function holds(entry: ZipEntry, s: Slot, limits: OpenLimits): boolean {
  if (s.data === null) return s.entry !== null && samePacked(s.entry, entry);
  if (s.data.isProven && entry.method === 8 && liesIn(entry, s.data.packed)) return true;
  const now = entryBytes(entry, limits, workMeter());
  return now.ok && sameBytes(now.bytes, s.data.bytes);
}

/** Whether the entry holds this very stream. */
function liesIn(entry: ZipEntry, packed: Packed): boolean {
  if (entry.crc !== packed.crc || entry.compressedSize !== packed.compressedSize) return false;
  let at = entry.dataStart;
  return packed.stretches.every((x) => {
    at += x.length;
    return sameBytes(entry.record.subarray(at - x.length, at), x);
  });
}

/** `doc` saved and opened under `limits`; each part it holds as `doc` does is the same object. */
export function reopenPackage(doc: OpenDocument, limits: OpenLimits): OpenResult {
  const m = model(doc);
  const before: ReadBefore = (entry, contentType) => {
    const at = m.index.get(partKey(partNameOf(entry.name)));
    const s = at === undefined ? undefined : m.slots[at];
    return s !== undefined && s.part.contentType === contentType && holds(entry, s, limits) ? s.part : null;
  };
  const bytes = savePackage(doc);
  const opened = openPackage(bytes, limits, [m.kind], undefined, before);
  if (opened.ok) savedAs(opened.doc, bytes);
  return opened;
}
