// The pieces of a pending insertion that an edit split, as a new link does, which no insertion holds (constructs/
// write-link.ts): each keeps the insertion's author and date, the first its w:id and the others new ones, which are no
// changes of the turn that split it. Words written into one under its stamp are no piece's: they stay when the turn's
// changes are rejected, which the honesty check compares.
import type { RevisionKey } from "@agentic-office/types";
import type { RawEntry, RawRegistry } from "./registry.ts";

/** The paragraph, author and date of a change of runs that inserts words; null for another change. */
function insertedIn(e: RawEntry): string | null {
  const at = e.elements[0];
  if (e.kind !== "insertion" || at === undefined || at.para < 0) return null;
  return [e.part, at.para, e.author, e.date].join("\u0000");
}

/** The insertions of `draft` that are pieces of one `base` holds: of its author and date, in one paragraph with it. */
export function splitInsertions(base: RawRegistry, draft: RawRegistry): Set<RevisionKey> {
  const held = new Set(
    draft.entries.flatMap((e) => (base.byKey.has(e.key) ? [insertedIn(e)] : [])),
  );
  const pieces = draft.entries.filter((e) => {
    const at = insertedIn(e);
    return at !== null && !base.byKey.has(e.key) && held.has(at);
  });
  return new Set(pieces.map((e) => e.key));
}
