// compare for workbooks: the changes between two files, whoever made them.
import { diffBooks, thingsOf, type BookDiff, type BookThings, type LostKind } from "@agentic-office/service/core/book-pairs";
import { cellKey } from "@agentic-office/service/ao/xlsx";
import type { Note, Refused } from "../types.ts";
import { bookReady } from "../book/open.ts";
import { changesOf, movedOf } from "./changes.ts";
import { addressOf } from "./lines.ts";
import type { BookCompared } from "../book/types.ts";

const LOST: Readonly<Record<LostKind, string>> = {
  charts: "charts",
  tables: "tables",
  colours: "conditional formats",
  lists: "rules for what may be typed",
  notes: "comments",
  links: "links",
  names: "defined names",
  pivots: "PivotTables",
  pictures: "pictures and drawings",
  macros: "macro parts",
};

/** What the program that wrote the newer file did all over it, which is nobody's change. */
export function notesOf(d: BookDiff, things: BookThings): Note[] {
  const notes = things.lost.map(({ kind, count }): Note => ({
    code: "lost",
    line: null,
    said: `The newer file has none of the ${count} ${LOST[kind]} that the older one has: the program that wrote it keeps none, and nobody took them out.`,
  }));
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
  const [a, b] = [await bookReady(old), await bookReady(now)];
  if (!a.ok) return { ok: false, refused: [a.refused] };
  if (!b.ok) return { ok: false, refused: [b.refused] };
  const d = diffBooks(a.book.model, b.book.model);
  const things = thingsOf(d);
  return { ok: true, format: "workbook", changes: changesOf(d, things), moved: movedOf(d), notes: notesOf(d, things) };
}
