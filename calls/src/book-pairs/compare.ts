// compare for workbooks: the changes between two files, whoever made them.
import { diffBooks, type BookDiff } from "@agentic-office/service/core/book-pairs";
import { cellKey } from "@agentic-office/service/ao/xlsx";
import { bookIn } from "../book/open.ts";
import type { BookCompared } from "../book/types.ts";
import type { Note, Refused } from "../types.ts";
import { changesOf, movedOf } from "./changes.ts";
import { addressOf } from "./lines.ts";

/** What the program that wrote the newer file did all over it, which is nobody's change. */
export function notesOf(d: BookDiff): Note[] {
  const notes: Note[] = [];
  if (d.without !== null) {
    const which = d.without === "now" ? "newer" : "older";
    notes.push({ code: d.without === "now" ? "values_gone" : "values_new", line: null, said: `The ${which} file holds no formula's value: the program that wrote it works none out, so no value is compared. Excel works them out as it opens the file.` });
  }
  const [first] = d.unreasoned;
  if (first !== undefined) {
    const sheet = d.now.sheets.find((s) => s.key === (first.now ?? first.old)?.at.sheet);
    const at = sheet === undefined ? null : addressOf(sheet, cellKey(first.is.row, first.is.col));
    const n = d.unreasoned.length;
    notes.push({
      code: "worked_out_elsewise",
      line: at,
      said: `${n === 1 ? "One result is" : `${n} results are`} another one though nothing ${n === 1 ? "it reads" : "they read"} changed, the first in ${at ?? "the newer file"}: the program that wrote the newer file works ${n === 1 ? "it" : "them"} out its own way, or on another day.`,
    });
  }
  return notes;
}

export async function compareBooks(old: Uint8Array, now: Uint8Array): Promise<BookCompared | Refused> {
  const [a, b] = [bookIn(old), bookIn(now)];
  if (!a.ok) return { ok: false, refused: [a.refused] };
  if (!b.ok) return { ok: false, refused: [b.refused] };
  const d = diffBooks(a.book.model, b.book.model);
  return { ok: true, format: "workbook", changes: changesOf(d), moved: movedOf(d), notes: notesOf(d) };
}
