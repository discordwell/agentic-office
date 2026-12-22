// A workbook read once for all that a check asks of the same bytes: a large one takes a second or two to read.
import { modelOf } from "../xlsx/layout.ts";

type Book = ReturnType<typeof modelOf>;
const read = new WeakMap<Uint8Array, Book>();

/** Why the bytes are no workbook ao can read, or what it reads of them. */
export function readBook(bytes: Uint8Array): Book {
  const book = read.get(bytes) ?? modelOf(bytes);
  read.set(bytes, book);
  return book;
}
