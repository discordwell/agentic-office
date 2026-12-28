// A workbook read once for all that a check asks of the same bytes: a large one takes a second or two to read.
import { sheetsNow, type BookRead } from "@agentic-office/service/ao/check";
import { readWorkbook } from "@agentic-office/service/core/sml";
import type { SheetKey } from "@agentic-office/types";
import { modelOf } from "@agentic-office/service/folder/xlsx";

type Book = ReturnType<typeof modelOf>;
const read = new WeakMap<Uint8Array, Book>();

/** Why the bytes are no workbook ao can read, or what it reads of them. */
export function readBook(bytes: Uint8Array): Book {
  const book = read.get(bytes) ?? modelOf(bytes);
  read.set(bytes, book);
  return book;
}

/**
 * The new workbook with each sheet under the number the old one has it under, by which the finders hold the two against
 * each other: a program that saves a workbook, as openpyxl and LibreOffice do, numbers its sheets anew, from 1 in their
 * order.
 */
export function numberedAs(was: BookRead, now: BookRead): BookRead {
  const pairs = [...sheetsNow(was.model, now.model)];
  const keys = new Map(pairs.map(([old, s]) => [s.name, old.key] as const));
  const [taken, fresh] = [new Set(was.model.sheets.map((s) => s.key)), now.model.sheets.filter((s) => !keys.has(s.name))];
  if (pairs.every(([old, s]) => old.key === s.key) && !fresh.some((s) => taken.has(s.key))) return now;
  const last = Math.max(...[...was.model.sheets, ...now.model.sheets].map((s) => s.key));
  for (const [k, s] of fresh.entries()) keys.set(s.name, (last + 1 + k) as SheetKey);
  const read = readWorkbook(now.doc, undefined, keys);
  return read.ok ? { doc: now.doc, model: read.model } : now;
}
