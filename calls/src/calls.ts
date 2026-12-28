// The two calls: a file's format found from its bytes, and the call of that format.
import { kindOfBytes } from "@agentic-office/service/core";
import { changeBook } from "./book/change.ts";
import { readBook } from "./book/read.ts";
import type { BookEdit } from "./book/types.ts";
import { change as changeWord } from "./change.ts";
import { read as readWord } from "./read.ts";
import type { Changed, ChangeOptions, Edit, Reading, ReadOptions, Refused } from "./types.ts";

export async function read(file: Uint8Array, options: ReadOptions = {}): Promise<Reading | Refused> {
  return kindOfBytes(file) === "spreadsheet" ? readBook(file, options) : readWord(file, options);
}

export async function change(file: Uint8Array, edits: readonly Edit[], options: ChangeOptions): Promise<Changed | Refused> {
  return kindOfBytes(file) === "spreadsheet" ? changeBook(file, edits as readonly BookEdit[], options) : changeWord(file, edits, options);
}
