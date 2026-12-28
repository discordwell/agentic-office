// A document written and opened again, as each write of a session checks what it wrote. A part no edit touched is
// copied into the new package as it lay packed in the old, so it is taken as it was read, and so is one whose bytes
// come out of the package as they went in: they were read when the edit was made.
import type { OpenDocument, OpenLimits, OpenResult } from "@agentic-office/contracts";
import { workMeter } from "../xml/meter.ts";
import { entryBytes } from "./inflate.ts";
import { model, openedFrom, openPackage, savePackage, type ReadBefore, type Slot } from "./package.ts";
import { partKey, partNameOf } from "./part-name.ts";
import { sameBytes, samePacked } from "./same-part.ts";
import type { ZipEntry } from "./zip-read.ts";

/** Whether the entry of the new package holds what the slot does. */
function holds(entry: ZipEntry, s: Slot, limits: OpenLimits): boolean {
  if (s.data === null) return s.entry !== null && samePacked(s.entry, entry);
  const now = entryBytes(entry, limits, workMeter());
  return now.ok && sameBytes(now.bytes, s.data);
}

/** What a save's bytes were opened as, for as long as somebody has them. */
const OPENED = new WeakMap<Uint8Array, { readonly doc: OpenDocument; readonly limits: OpenLimits }>();

/** The document that bytes a save gave were opened as when it was checked; undefined for any others. */
export const openedAs = (bytes: Uint8Array): OpenDocument | undefined => OPENED.get(bytes)?.doc;

/** `doc` saved and opened under `limits`; each part it holds as `doc` does is the same object. */
export function reopenPackage(doc: OpenDocument, limits: OpenLimits): OpenResult {
  const bytes = savePackage(doc);
  const had = OPENED.get(bytes);
  if (had?.limits === limits) return { ok: true, doc: had.doc };
  const m = model(doc);
  const before: ReadBefore = (entry, contentType) => {
    const at = m.index.get(partKey(partNameOf(entry.name)));
    const s = at === undefined ? undefined : m.slots[at];
    return s !== undefined && s.part.contentType === contentType && holds(entry, s, limits) ? s.part : null;
  };
  const r = openPackage(bytes, limits, [m.kind], undefined, before);
  if (r.ok) {
    OPENED.set(bytes, { doc: r.doc, limits });
    openedFrom(r.doc, bytes);
  }
  return r;
}
