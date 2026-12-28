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

/** An insertion of `base` as `draft` has it, in the pieces that an edit split it into, in their order; none where it is gone. */
export function piecesOf(r: RawEntry, base: RawRegistry, draft: RawRegistry): readonly RawEntry[] {
  const at = draft.entries.findIndex((e) => e.key === r.key);
  const [first] = at < 0 ? [] : draft.entries.slice(at);
  const place = first === undefined ? null : insertedIn(first);
  if (first === undefined || place === null) return [];
  const later = draft.entries.slice(at + 1).filter((e) => insertedIn(e) === place);
  const next = later.findIndex((e) => base.byKey.has(e.key));
  return [first, ...later.slice(0, next < 0 ? later.length : next)];
}
