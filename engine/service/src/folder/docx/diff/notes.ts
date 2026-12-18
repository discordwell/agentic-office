// notes.md as a save reads it where a note's words may change (FolderSwitches.notes): a changed line is a text change
// of its note's paragraph, as a body line's. A note goes with its reference, so a deleted note line is no change when
// the body drops its [^n] too, or when every line of its note is deleted, which drops it (new-notes.ts); a deleted
// later paragraph alone is refused. A new note's lines are read apart (new-notes.ts); any other new line is refused.
import type { FolderLine } from "@agentic-office/contracts/folder";
import { NOTES_FILE } from "../parse/file.ts";
import type { BaseView } from "./base.ts";
import { Collect } from "./collect.ts";
import { lineText } from "./line.ts";
import { problem, type Refusal } from "./problems.ts";

const KEPT: Refusal = {
  code: "not_expressible",
  capability: null,
  said: "A note's later paragraph stays while its note does: change its words here, or delete all its note's lines to delete the note.",
};
const NEW: Refusal = {
  code: "not_expressible",
  capability: null,
  said: "A new line here adds no paragraph to a note the document has. A new note is a line [^N]: its words, N a number no note has, with [^N] right after its words in the body.",
};

/** The note reference tokens the agent's lines outside notes.md still hold. */
function heldRefs(now: ReadonlyMap<string, readonly FolderLine[]>): Set<string> {
  const held = new Set<string>();
  for (const [path, lines] of now) {
    if (path === NOTES_FILE) continue;
    for (const l of lines) {
      const tokens = l.kind === "block" ? l.text : l.kind === "row" ? l.cells.flat(2) : [];
      for (const t of tokens) if (t.t === "atom" && t.atom === "note_ref") held.add(t.token);
    }
  }
  return held;
}

/**
 * The notes group's changes, walked into `mine`, passed on to `out`: text and format changes as they are, a deleted
 * note's lines when the body no longer holds its reference or the note is `dropped` (all its lines deleted), and a
 * problem for every other deletion or new line.
 */
export function passNotes(
  view: BaseView,
  mine: Collect,
  now: ReadonlyMap<string, readonly FolderLine[]>,
  out: Collect,
  dropped: ReadonlySet<string>,
): void {
  const held = new Set([...heldRefs(now)].filter((r) => !dropped.has(r)));
  out.problems.push(...mine.problems);
  out.notes.push(...mine.notes);
  for (const [p, a] of mine.pinned) out.pinned.set(p, a);
  for (const c of mine.result().changes) {
    if (c.c === "text" || c.c === "format") out.change(out.key(c.at), c);
    else if (c.c === "deleted")
      c.anchors.forEach((anchor, k) => {
        const line = view.entries.get(anchor)?.line;
        const first = line?.kind === "block" ? line.text[0] : undefined;
        const ref = first?.t === "atom" && first.atom === "note_ref" ? first.token : null;
        if (ref === null || held.has(ref))
          out.problems.push(problem(KEPT, c.was[k] ?? null, null, line ? lineText(line) : null));
      });
    else if (c.c === "inserted")
      for (const at of c.at) out.problems.push(problem(NEW, at, null, null));
  }
}
