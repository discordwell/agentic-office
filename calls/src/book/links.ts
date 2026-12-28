// Workbooks handed in with a call, which formulas of the file read: their values are taken into what the file remembers
// of them, as Excel does when both are open, and every formula that reads them is worked out from those.
import { fileName, formulaCells } from "@agentic-office/service/core/calc";
import { replaceParts } from "@agentic-office/service/core";
import { linkEdits, type OtherBook } from "@agentic-office/service/core/sheet-write";
import { translateFormula } from "@agentic-office/service/core/formula";
import { readWorkbook, type WorkbookModel } from "@agentic-office/service/core/sml";
import type { Note, Refusal } from "../types.ts";
import { bookReady } from "./open.ts";
import { isPlace, placeOf, type Place } from "./address.ts";
import type { Reader } from "./reader.ts";
import { inMemory, workedOut, type InMemory } from "./session.ts";

/** Every formula in what an edit gives, without its "=": a value, or a part of a line. */
function* formulasIn(given: unknown): Iterable<string> {
  if (typeof given === "string") for (const part of given.split(/\n|\|/u)) {
    const at = part.indexOf("=");
    if (at >= 0 && part.includes("[", at)) yield part.slice(at + 1).trim();
  }
  else if (Array.isArray(given)) for (const x of given) yield* formulasIn(x);
  else if (typeof given === "object" && given !== null && !(given instanceof Uint8Array)) for (const x of Object.values(given)) yield* formulasIn(x);
}

/** The formulas that an edit puts into more cells than one, or into another than it stood in, as they read there. */
function* carriedBy(e: unknown, model: WorkbookModel): Iterable<string> {
  const given = (typeof e === "object" && e !== null ? e : {}) as Partial<Record<"copy" | "to" | "cells" | "formula", unknown>>;
  const areaOf = (address: unknown): Place | null => { const p = typeof address === "string" ? placeOf(model, address) : null; return p !== null && isPlace(p) && p.area !== null ? p : null; };
  const [from, to, over] = [areaOf(given.copy), areaOf(given.to), areaOf(given.cells)];
  if (from?.area != null && to?.area != null)
    for (const row of from.sheet.cells.rowNumbers())
      if (row >= from.area.top && row <= from.area.bottom)
        for (const c of from.sheet.cells.row(row)) {
          if (c.formula === null || !c.formula.stored.includes("[") || c.at.col < from.area.left || c.at.col > from.area.right) continue;
          yield translateFormula(c.formula.stored, c.at, { row: row + to.area.top - from.area.top, col: c.at.col + to.area.left - from.area.left })?.text ?? "";
        }
  if (over?.area == null || typeof given.formula !== "string" || !given.formula.includes("[")) return;
  const { top, bottom, left, right } = over.area;
  // The cells at the corners read what those between them do, but for a few.
  for (const row of new Set([top, bottom])) for (const col of new Set([left, right])) yield translateFormula(given.formula.replace(/^=/u, ""), { row: top, col: left }, { row, col })?.text ?? "";
  for (let row = top; row <= Math.min(bottom, top + MOST_ROWS); row++) yield translateFormula(given.formula.replace(/^=/u, ""), { row: top, col: left }, { row, col: left })?.text ?? "";
}
/** Rows of a range whose formulas are looked at one by one. */
const MOST_ROWS = 2000;

/** The file with what it remembers of `books` as they are now; or why one of them cannot be read. */
export async function withBooks(from: InMemory, books: Readonly<Record<string, Uint8Array>>, edits: readonly unknown[], reader: Reader, limitMs: number): Promise<{ readonly at: InMemory; readonly notes: readonly Note[] } | Refusal> {
  const others: OtherBook[] = [];
  for (const [file, bytes] of Object.entries(books)) {
    const read = await bookReady(bytes);
    if (!read.ok) return { edit: null, code: "book_unread", said: `${file}, handed in as \`books\`, cannot be read: ${read.refused.said}` };
    // One whose formulas a script left without values has those that a call on itself would give it.
    const own = inMemory(read.file, read.book);
    const isBare = formulaCells(read.book.model).some((c) => c.cached === null);
    const { model } = (isBare ? (await workedOut(own, reader, "missing", limitMs)).at : own).book;
    others.push({ file, model });
  }
  const { doc, model } = from.book;
  const formulas = [...formulaCells(model).flatMap((c) => (c.formula === null ? [] : [c.formula.stored])), ...model.names.map((n) => n.formula), ...formulasIn(edits), ...edits.flatMap((e) => [...carriedBy(e, model)])];
  const { edits: written, lost, unread } = linkEdits(doc, model, others, formulas);
  const [gone] = lost;
  if (gone !== undefined) return { edit: null, code: "books_unfit", said: `${gone.file}, handed in as \`books\`, has no sheet ${gone.sheet}, which a formula reads: its sheets are ${others.find((o) => o.file === gone.file)?.model.sheets.map((s) => s.name).join(", ") ?? ""}. Hand in the workbook that has it, or write the formula another way first.` };
  const notes = unread.map((file): Note => ({ code: "book_unused", line: null, said: `No formula of the workbook reads ${file}, handed in as \`books\`: they name ${model.links.length === 0 ? "no other workbook" : model.links.map((l) => (l.target === null ? "one with no name" : fileName(l.target))).join(", ")}.` }));
  if (written.length === 0) return { at: from, notes };
  const made = replaceParts(doc, written);
  const read = made.ok ? readWorkbook(made.doc) : null;
  if (!made.ok || read?.ok !== true) return { edit: null, code: "book_unread", said: "What the workbook remembers of the ones handed in as `books` could not be written." };
  return { at: (await workedOut(from, reader, "links", limitMs, { doc: made.doc, model: read.model })).at, notes };
}
