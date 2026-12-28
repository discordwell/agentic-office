// A document written and opened again, as each write of a session checks what it wrote. A part no edit touched is
// copied into the new package as it lay packed in the old, so it is taken as it was read, and so is one whose bytes
// come out of the package as they went in: they were read when the edit was made.
import type { OpenDocument, OpenLimits, OpenResult } from "@agentic-office/contracts";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import { workMeter } from "../xml/meter.ts";
import { entryBytes } from "./inflate.ts";
import type { Packed } from "./part-data.ts";
import { model, openedAsWritten, openSteps, type ReadBefore, type Slot } from "./package.ts";
import { partKey, partNameOf } from "./part-name.ts";
import { sameBytes, samePacked } from "./packed.ts";
import { decodePart } from "./xml-part.ts";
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

/**
 * A file opened as openPackage opens it, sooner where most of it stands in `doc` too, as in another version of one file:
 * a part that both hold is the same object, and one with other text is read only where the two texts differ.
 */
export const openPackageLike = (bytes: Uint8Array, limits: OpenLimits, doc: OpenDocument): OpenResult => atOnce(likeSteps(bytes, limits, doc));

/** As openPackageLike, in steps. */
export function* likeSteps(bytes: Uint8Array, limits: OpenLimits, doc: OpenDocument): Steps<OpenResult> {
  const m = model(doc);
  const before: ReadBefore = (entry, contentType) => {
    const at = m.index.get(partKey(partNameOf(entry.name)));
    const s = at === undefined ? undefined : m.slots[at];
    if (s === undefined || s.part.contentType !== contentType) return null;
    if (s.data === null && s.entry !== null && samePacked(s.entry, entry)) return s.part;
    const was = s.part.xml;
    const now = was === null ? null : entryBytes(entry, limits, workMeter());
    if (was === null || now === null || !now.ok) return null;
    const read = decodePart(s.part.name, now.bytes, workMeter());
    if (!read.ok || read.xml.encoding !== was.encoding) return null;
    if (read.xml.text === was.text) return s.part;
    const xml = was.withText(read.xml.text, workMeter());
    return xml === null ? null : { ...s.part, xml };
  };
  return yield* openSteps(bytes, limits, [m.kind], undefined, before);
}

/** `doc` saved and opened under `limits`; each part it holds as `doc` does is the same object. */
export const reopenPackage = (doc: OpenDocument, limits: OpenLimits): OpenResult => atOnce(reopenSteps(doc, limits));

/** As reopenPackage, in steps. */
export function* reopenSteps(doc: OpenDocument, limits: OpenLimits): Steps<OpenResult> {
  const m = model(doc);
  const before: ReadBefore = (entry, contentType) => {
    const at = m.index.get(partKey(partNameOf(entry.name)));
    const s = at === undefined ? undefined : m.slots[at];
    return s !== undefined && s.part.contentType === contentType && holds(entry, s, limits) ? s.part : null;
  };
  return yield* openedAsWritten(doc, limits, before);
}

/** The bytes `doc` was saved to, opened: with nobody between the two, every part is that of `doc`, and none is unpacked. */
export const openOwn = (doc: OpenDocument, limits: OpenLimits): OpenResult => atOnce(ownSteps(doc, limits));

/** As openOwn, in steps. */
export function* ownSteps(doc: OpenDocument, limits: OpenLimits): Steps<OpenResult> {
  const m = model(doc);
  return yield* openedAsWritten(doc, limits, (entry, contentType) => {
    const at = m.index.get(partKey(partNameOf(entry.name)));
    const s = at === undefined ? undefined : m.slots[at];
    return s?.part.contentType === contentType ? s.part : null;
  });
}
