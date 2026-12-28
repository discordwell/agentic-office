// notes.md as a save reads it where a note's words may change (FolderSwitches.notes): a changed line is a text change
// of its note's paragraph, as a body line's. A note goes with its reference, so a deleted note line is no change when
// the body drops its [^n] too, or when every line of its note is deleted, which drops it (new-notes.ts); a deleted
// later paragraph alone is refused. A new note's lines are read apart (new-notes.ts); any other new line is refused.
import type { FolderChange, FolderLine, FolderProblem } from "@agentic-office/contracts/folder";
import { atomText } from "@agentic-office/contracts/marks";
import { NOTES_FILE } from "../parse/file.ts";
import type { BaseView } from "./base.ts";
import { Collect } from "./collect.ts";
import { leaves } from "./leaves.ts";
import { lineText } from "./line.ts";
import type { NotesRead } from "./new-notes.ts";
import { baseNotes, ownMark } from "./note-readings.ts";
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

/**
 * A notes.md line's text as the folder writes it: its note's mark with a colon on the note's first paragraph (`own`),
 * without one on a later one. A line's text prints its mark as an object of its words, and a later paragraph none.
 */
function asNoteLine(text: string, mark: string, own: boolean): string {
  const [, lead = "", words = ""] = /^((?:\{[0-9a-z]{6}\} ?)?(?:\[[^\]^][^\]]*\] )?)([\s\S]*)$/u.exec(text) ?? [];
  const rest = (own && words.startsWith(mark) ? words.slice(mark.length) : words).trimStart();
  return `${lead}${mark}${own ? ":" : ""} ${rest}`.trimEnd();
}

/** The notes group's problems, each line to write as notes.md writes it. */
function asNoteLines(problems: readonly FolderProblem[], lines: readonly FolderLine[]): FolderProblem[] {
  const marks = new Map<number, { readonly mark: string; readonly own: boolean }>();
  let mark = "";
  for (const l of lines) {
    const own = ownMark(l);
    if (own !== null) mark = atomText(own);
    if (l.kind === "block" && mark !== "") marks.set(l.at.line, { mark, own: own !== null });
  }
  return problems.map((p) => {
    const at = p.at === null ? undefined : marks.get(p.at.line);
    const text = (t: string | null): string | null =>
      t === null || at === undefined ? t : asNoteLine(t, at.mark, at.own);
    return { ...p, wrote: text(p.wrote), instead: text(p.instead) };
  });
}

/** The note reference tokens the agent's lines outside notes.md still hold. */
function heldRefs(now: ReadonlyMap<string, readonly FolderLine[]>): Set<string> {
  const held = new Set<string>();
  for (const [path, lines] of now) {
    if (path === NOTES_FILE) continue;
    for (const l of lines) {
      const tokens = l.kind === "block" ? l.text : l.kind === "row" ? l.cells.flat(2) : [];
      for (const t of leaves(tokens)) if (t.t === "atom" && t.atom === "note_ref") held.add(t.token);
    }
  }
  return held;
}

/** A note's new words less the mark its line shows, where the note itself holds none (TextBlock.opens). */
function unopened(view: BaseView, c: TextChange): TextChange {
  const block = view.base.blocks.get(c.anchor)?.block;
  const mark = block !== undefined && "opens" in block ? block.opens : undefined;
  if (mark === undefined || !c.after.startsWith(mark)) return c;
  const marks = c.marks?.map((m) => ({ ...m, from: m.from - mark.length, to: m.to - mark.length }));
  return { ...c, after: c.after.slice(mark.length), ...(marks === undefined ? {} : { marks }) };
}
type TextChange = Extract<FolderChange, { c: "text" }>;

/**
 * The notes group's changes, walked into `mine`, passed on to `out`: text and format changes as they are, a deleted
 * note's lines, its later paragraphs' too, when the body no longer holds its reference or the note is `dropped` (its
 * first line deleted), and a problem for every other deletion or new line. `unread`: the marks of the lines refused as
 * they stand.
 */
export function passNotes(
  view: BaseView,
  mine: Collect,
  now: ReadonlyMap<string, readonly FolderLine[]>,
  out: Collect,
  { dropped, unread }: Pick<NotesRead, "dropped" | "unread">,
): void {
  const held = new Set([...heldRefs(now)].filter((r) => !dropped.has(r)));
  const notes = baseNotes(view);
  const told = asNoteLines(mine.problems, now.get(NOTES_FILE) ?? []);
  out.problems.push(...told);
  out.notes.push(...mine.notes);
  mine.problems.forEach((p, k) => {
    const a = mine.pinned.get(p);
    if (a !== undefined) out.pinned.set(told[k] ?? p, a);
  });
  for (const c of mine.result().changes) {
    if (c.c === "text") out.change(out.key(c.at), unopened(view, c));
    else if (c.c === "format") out.change(out.key(c.at), c);
    else if (c.c === "deleted")
      c.anchors.forEach((anchor, k) => {
        const line = view.entries.get(anchor)?.line;
        const note = notes.find((n) => n.paras.includes(anchor))?.mark;
        // A line of its number that no save can read is told on that line.
        if (note !== undefined && (unread.has(note) || !held.has(note))) return;
        out.problems.push(problem(KEPT, c.was[k] ?? null, null, line ? lineText(line) : null));
      });
    else if (c.c === "inserted")
      for (const at of c.at) out.problems.push(problem(NEW, at, null, null));
  }
}
