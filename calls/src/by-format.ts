// read and change: a file's format found from its bytes, and that format's own two calls.
import { DEFAULT_LIMITS, kindOfBytes } from "@agentic-office/service/core";
import { changeWord } from "./change.ts";
import { changeDeckFile } from "./deck/change.ts";
import { readDeckFile } from "./deck/read.ts";
import { readWord } from "./read.ts";
import type { DeckEdit } from "./deck/types.ts";
import type { Changed, ChangeOptions, Edit, Format, Reading, ReadOptions, Refused } from "./types.ts";

interface Calls {
  read(file: Uint8Array, options: ReadOptions): Promise<Reading | Refused>;
  change(file: Uint8Array, edits: readonly Edit[], options: ChangeOptions): Promise<Changed | Refused>;
}

const WORD: Calls = { read: readWord, change: changeWord };
/** The formats served. Any other file is answered by Word's calls, which say that it is none of theirs. */
const SERVED: Partial<Record<Format, Calls>> = {
  word: WORD,
  deck: { read: readDeckFile, change: (file, edits, options) => changeDeckFile(file, edits as readonly DeckEdit[], options) },
};

const FORMATS = { wordprocessing: "word", spreadsheet: "workbook", presentation: "deck" } as const;
/** A PDF's header stands in its first kilobyte, and not always first in it. */
const isPdf = (file: Uint8Array): boolean => new TextDecoder("latin1").decode(file.subarray(0, 1024)).includes("%PDF-");

function formatOf(file: Uint8Array): Format | null {
  const kind = kindOfBytes(file, DEFAULT_LIMITS);
  if (kind !== null) return FORMATS[kind];
  return isPdf(file) ? "pdf" : null;
}
const callsOf = (file: Uint8Array): Calls => SERVED[formatOf(file) ?? "word"] ?? WORD;

/** A file's lines, in the order its folder has them, and its facts. */
export async function read(file: Uint8Array, options: ReadOptions = {}): Promise<Reading | Refused> {
  return callsOf(file).read(file, options);
}

export async function change(file: Uint8Array, edits: readonly Edit[], options: ChangeOptions): Promise<Changed | Refused> {
  return callsOf(file).change(file, edits, options);
}
