// A document written and opened again, as each write of a session checks what it wrote. A part no edit touched is
// copied into the new package as it lay packed in the old, so it is taken as it was read: a write reads anew what it
// changed, and its time does not grow with the rest of the file.
import type { OpenDocument, OpenLimits, OpenResult } from "@agentic-office/contracts";
import { model, openPackage, savePackage, type ReadBefore } from "./package.ts";
import { partKey, partNameOf } from "./part-name.ts";
import { samePacked } from "./same-part.ts";

/** `doc` saved and opened under `limits`; each part the save copied is the same object as in `doc`. */
export function reopenPackage(doc: OpenDocument, limits: OpenLimits): OpenResult {
  const m = model(doc);
  const before: ReadBefore = (entry, contentType) => {
    const at = m.index.get(partKey(partNameOf(entry.name)));
    const s = at === undefined ? undefined : m.slots[at];
    return s?.entry != null &&
      s.data === null &&
      s.part.contentType === contentType &&
      samePacked(s.entry, entry)
      ? s.part
      : null;
  };
  return openPackage(savePackage(doc), limits, [m.kind], undefined, before);
}
