// A document written and opened again, as each write of a session checks what it wrote. A part no edit touched is
// copied into the new package as it lay packed in the old, so it is taken as it was read, and so is one whose bytes
// come out of the package as they went in: they were read when the edit was made.
import type { OpenDocument, OpenLimits, OpenResult } from "@agentic-office/contracts";
import { workMeter } from "../xml/meter.ts";
import { entryBytes } from "./inflate.ts";
import { model, openPackage, savePackage, type ReadBefore, type Slot } from "./package.ts";
import { partKey, partNameOf } from "./part-name.ts";
import { sameBytes, samePacked } from "./same-part.ts";
import type { ZipEntry } from "./zip-read.ts";

/** Whether the entry of the new package holds what the slot does. */
function holds(entry: ZipEntry, s: Slot, limits: OpenLimits): boolean {
  if (s.data === null) {
    if (s.entry === null || s.entry.size !== entry.size || s.entry.crc !== entry.crc) return false;
    if (samePacked(s.entry, entry)) return true;
    // Another program packs the same XML otherwise, and unpacking it takes less than reading it.
    const [was, now] = s.part.xml === null ? [] : [entryBytes(s.entry, limits, workMeter()), entryBytes(entry, limits, workMeter())];
    return was?.ok === true && now?.ok === true && sameBytes(was.bytes, now.bytes);
  }
  const now = entryBytes(entry, limits, workMeter());
  return now.ok && sameBytes(now.bytes, s.data);
}

/** The parts of these documents as they were read, for each entry that holds what one of them does under its name. */
const readIn = (docs: readonly OpenDocument[], limits: OpenLimits): ReadBefore => {
  const models = docs.map(model);
  return (entry, contentType) => {
    for (const m of models) {
      const at = m.index.get(partKey(partNameOf(entry.name)));
      const s = at === undefined ? undefined : m.slots[at];
      if (s !== undefined && s.part.contentType === contentType && holds(entry, s, limits)) return s.part;
    }
    return null;
  };
};

/** `doc` saved and opened under `limits`; each part it holds as `doc` does is the same object. */
export const reopenPackage = (doc: OpenDocument, limits: OpenLimits): OpenResult =>
  openPackage(savePackage(doc), limits, [model(doc).kind], undefined, readIn([doc], limits));

/** Another version of a file opened beside those that are open: what it shares with one of them is not read again. */
export const openBeside = (bytes: Uint8Array, limits: OpenLimits, docs: readonly OpenDocument[]): OpenResult =>
  openPackage(bytes, limits, [...new Set(docs.map((d) => model(d).kind))], undefined, readIn(docs, limits));
