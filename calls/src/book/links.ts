// Workbooks handed in with a call, which formulas of the file read: their values are taken into what the file remembers
// of them, as Excel does when both are open, and every formula that reads them is worked out from those.
import { formulaCells } from "@agentic-office/service/core/calc";
import { replaceParts } from "@agentic-office/service/core";
import { linkEdits, type OtherBook } from "@agentic-office/service/core/sheet-write";
import { readWorkbook } from "@agentic-office/service/core/sml";
import type { Refusal } from "../types.ts";
import { bookReady } from "./open.ts";
import type { Reader } from "./reader.ts";
import { workedOut, type InMemory } from "./session.ts";

/** Every formula in what an edit gives, without its "=": a value, or a part of a line. */
function* formulasIn(given: unknown): Iterable<string> {
  if (typeof given === "string") for (const part of given.split(/\n|\|/u)) {
    const at = part.indexOf("=");
    if (at >= 0 && part.includes("[", at)) yield part.slice(at + 1).trim();
  }
  else if (Array.isArray(given)) for (const x of given) yield* formulasIn(x);
  else if (typeof given === "object" && given !== null && !(given instanceof Uint8Array)) for (const x of Object.values(given)) yield* formulasIn(x);
}

/** The file with what it remembers of `books` as they are now; or why one of them cannot be read. */
export async function withBooks(from: InMemory, books: Readonly<Record<string, Uint8Array>>, edits: readonly unknown[], reader: Reader, limitMs: number): Promise<InMemory | Refusal> {
  const others: OtherBook[] = [];
  for (const [file, bytes] of Object.entries(books)) {
    const read = await bookReady(bytes);
    if (!read.ok) return { edit: null, code: "book_unread", said: `${file}, handed in as \`books\`, cannot be read: ${read.refused.said}` };
    others.push({ file, model: read.book.model });
  }
  const { doc, model } = from.book;
  const formulas = [...formulaCells(model).flatMap((c) => (c.formula === null ? [] : [c.formula.stored])), ...model.names.map((n) => n.formula), ...formulasIn(edits)];
  const made = replaceParts(doc, linkEdits(doc, model, others, formulas));
  const read = made.ok ? readWorkbook(made.doc) : null;
  if (!made.ok || read?.ok !== true) return { edit: null, code: "book_unread", said: "What the workbook remembers of the ones handed in as `books` could not be written." };
  return (await workedOut(from, reader, "links", limitMs, { doc: made.doc, model: read.model })).at;
}
