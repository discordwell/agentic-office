// notes.md as a save reads it where a note's words may change (FolderSwitches.notes): a changed line is a text change
// of its note's paragraph, as a body line's. A note goes with its reference, so a deleted note line is no change when
// the body drops its [^n] too, and refused when the body keeps it; a new line is refused.
import type { FolderLine } from "@agentic-office/contracts/folder";
import { NOTES_FILE } from "../parse/file.ts";
import type { BaseView } from "./base.ts";
import { Collect } from "./collect.ts";
import { lineText } from "./line.ts";
import { problem, type Refusal } from "./problems.ts";

const KEPT: Refusal = {
  code: "not_expressible",
  capability: null,
  said: "A note's line stays: change its words here, and delete a note by deleting its [^n] from the line in the body that holds it.",
};
const NEW: Refusal = {
  code: "not_expressible",
  capability: null,
  said: "A new line here makes no note: a note's words go on its own line, and a new note is not written yet.",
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
 * note's lines when the body no longer holds its reference, and a problem for every other deletion or new line.
 */
export function passNotes(
  view: BaseView,
  mine: Collect,
  now: ReadonlyMap<string, readonly FolderLine[]>,
  out: Collect,
): void {
  const held = heldRefs(now);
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
