// compare for workbooks: the changes between two files, whoever made them.
import { diffBooks, thingsOf, unsaidIn, type BookDiff, type BookThings, type LostKind, type UnsaidKind } from "@agentic-office/service/core/book-pairs";
import { cellKey } from "@agentic-office/service/ao/xlsx";
import type { CompareOptions, Note, Refused } from "../types.ts";
import { isReader, readerOf } from "../book/reader.ts";
import { bookReady, type Book } from "../book/open.ts";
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

const UNSAID: Readonly<Record<UnsaidKind, string>> = {
  pictures: "has other pictures or shapes, or has them elsewhere",
  protection: "is protected otherwise",
  groups: "has other groups of rows or columns",
  breaks: "ends its pages after other rows or columns",
  words: "shows some words within a cell otherwise, as in bold",
  screen: "shows otherwise on the screen: its zoom, its grid, its tab's colour",
  table_looks: "has a table of another style, or with other rows chosen by its buttons",
  messages: "says something else to who types into a list of choices",
  resolved: "has comments that were marked as done, or open again",
  book_protection: "The workbook is protected otherwise",
};

/** What differs between two files that no line has a word for, `more` what that means to who asked. */
export function unsaidNotes(old: Book, now: Book, d: BookDiff, more: string): Note[] {
  return unsaidIn(old, now, d).map(({ kind, sheet }) => ({ code: "no_word", line: sheet, said: `${sheet === null ? "" : `${sheet} `}${UNSAID[kind]}. No line of a workbook has words for that${more}.` }));
}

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

export async function compareBooks(old: Uint8Array, now: Uint8Array, { country }: CompareOptions = {}): Promise<BookCompared | Refused> {
  const reader = readerOf({ country });
  if (!isReader(reader)) return { ok: false, refused: [reader] };
  const a = await bookReady(old);
  const b = await bookReady(now, a);
  if (!a.ok) return { ok: false, refused: [a.refused] };
  if (!b.ok) return { ok: false, refused: [b.refused] };
  const d = diffBooks(a.book.model, b.book.model);
  const things = thingsOf(d);
  return { ok: true, format: "workbook", changes: changesOf(d, reader.habits, things), moved: movedOf(d), notes: [...notesOf(d, things), ...unsaidNotes(a.book, b.book, d, ", and no change tells it")] };
}
