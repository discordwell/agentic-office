// compare for workbooks: the changes between two files, whoever made them.
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { diffBooks, type BookDiff } from "@agentic-office/service/core/book-pairs";
import { readWorkbook, type WorkbookModel } from "@agentic-office/service/core/sml";
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import { cellKey } from "@agentic-office/service/ao/xlsx";
import { openFile } from "../open.ts";
import type { Note, Refusal, Refused } from "../types.ts";
import { changesOf, movedOf } from "./changes.ts";
import { addressOf } from "./lines.ts";
import type { BookCompared } from "./types.ts";

export interface OpenBook {
  readonly ok: true;
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}
type Opened = OpenBook | { readonly ok: false; readonly refused: Refusal };

const refusedBook = ({ reason, detail }: PackageRefusal): Opened => {
  const [code, said] =
    reason === "encrypted" ? ["encrypted", "The file is encrypted: only its password opens it."] : ["file_unreadable", `The file does not read as a workbook: ${detail}.`];
  return { ok: false, refused: { edit: null, code, said } };
};

/** What a workbook takes to hold, for each byte of its file: its parts unpacked, their tokens and its cells. */
const UNPACKED = 12;

/** A workbook's bytes opened and read, or why they are not. */
export function openBook(bytes: Uint8Array): Opened {
  const file = openFile(bytes);
  return file.held("workbook model", (): Opened => {
    const opened = openPackage(file.bytes, DEFAULT_LIMITS, ["spreadsheet"]);
    if (!opened.ok) return refusedBook(opened.refusal);
    const read = readWorkbook(opened.doc);
    if (!read.ok) return refusedBook(read.refusal);
    file.weight = bytes.length * UNPACKED;
    return { ok: true, doc: opened.doc, model: read.model };
  });
}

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
  const [a, b] = [openBook(old), openBook(now)];
  if (!a.ok) return { ok: false, refused: [a.refused] };
  if (!b.ok) return { ok: false, refused: [b.refused] };
  const d = diffBooks(a.model, b.model);
  return { ok: true, format: "workbook", changes: changesOf(d), moved: movedOf(d), notes: notesOf(d) };
}
