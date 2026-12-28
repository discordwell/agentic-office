// read and change: a file's format found from its bytes, and that format's own two calls.
import { DEFAULT_LIMITS, kindOfBytes } from "@agentic-office/service/core";
import { changeBook } from "./book/change.ts";
import { readBook } from "./book/read.ts";
import { changeWord } from "./change.ts";
import { readWord } from "./read.ts";
import type { Changed, ChangeOptions, Edit, Format, Reading, ReadOptions, Refused } from "./types.ts";

interface Calls {
  read(file: Uint8Array, options: ReadOptions): Promise<Reading | Refused>;
  change(file: Uint8Array, edits: readonly Edit[], options: ChangeOptions): Promise<Changed | Refused>;
}

const WORD: Calls = { read: readWord, change: changeWord };
/** The formats served. Any other file is answered by Word's calls, which say that it is none of theirs. */
const SERVED: Partial<Record<Format, Calls>> = { word: WORD, workbook: { read: readBook, change: changeBook } };

const FORMATS = { wordprocessing: "word", spreadsheet: "workbook", presentation: "deck" } as const;
/** A PDF's header stands in its first kilobyte, and not always first in it. */
const isPdf = (file: Uint8Array): boolean => new TextDecoder("latin1").decode(file.subarray(0, 1024)).includes("%PDF-");

function formatOf(file: Uint8Array): Format | null {
  const kind = kindOfBytes(file, DEFAULT_LIMITS);
  if (kind !== null) return FORMATS[kind];
  return isPdf(file) ? "pdf" : null;
}
const callsOf = (file: Uint8Array): Calls => SERVED[formatOf(file) ?? "word"] ?? WORD;

/** The bytes of a file as a program that is in no typed language may give them; null for what is none. */
const bytesOf = (file: unknown): Uint8Array | null =>
  file instanceof Uint8Array ? file : file instanceof ArrayBuffer ? new Uint8Array(file) : null;
const NO_BYTES: Refused = {
  ok: false,
  refused: [{ edit: null, code: "file_unread", said: "The file is given as its bytes, in a Uint8Array." }],
};

/** A file's lines, in the order its folder has them, and its facts. */
export async function read(file: Uint8Array, options: ReadOptions = {}): Promise<Reading | Refused> {
  const bytes = bytesOf(file);
  if (bytes === null) return NO_BYTES;
  const { part, find } = (options ?? {}) as Readonly<Record<string, unknown>>;
  if ([part, find].some((x) => x !== undefined && typeof x !== "string"))
    return { ok: false, refused: [{ edit: null, code: "options_unread", said: "`part` and `find` are words." }] };
  return callsOf(bytes).read(bytes, options ?? {});
}

export async function change(file: Uint8Array, edits: readonly Edit[], options: ChangeOptions): Promise<Changed | Refused> {
  const bytes = bytesOf(file);
  return bytes === null ? NO_BYTES : callsOf(bytes).change(bytes, edits, options);
}
