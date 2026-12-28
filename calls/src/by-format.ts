// read and change: a file's format found from its bytes, and that format's own two calls.
import { DEFAULT_LIMITS, kindOfBytes } from "@agentic-office/service/core";
import { changeWord } from "./change.ts";
import { compareDeck } from "./deck/compare.ts";
import { joinDeck } from "./deck/join.ts";
import type { DeckCompared, DeckJoined } from "./deck/types.ts";
import { readWord } from "./read.ts";
import type { Changed, ChangeOptions, Edit, Format, JoinOptions, Reading, ReadOptions, Refused, Versions } from "./types.ts";

interface Calls {
  read(file: Uint8Array, options: ReadOptions): Promise<Reading | Refused>;
  change(file: Uint8Array, edits: readonly Edit[], options: ChangeOptions): Promise<Changed | Refused>;
}

const WORD: Calls = { read: readWord, change: changeWord };
/** The formats served. Any other file is answered by Word's calls, which say that it is none of theirs. */
const SERVED: Partial<Record<Format, Calls>> = { word: WORD };

const FORMATS = { wordprocessing: "word", spreadsheet: "workbook", presentation: "deck" } as const;
/** A PDF's header stands in its first kilobyte, and not always first in it. */
const isPdf = (file: Uint8Array): boolean => new TextDecoder("latin1").decode(file.subarray(0, 1024)).includes("%PDF-");

function formatOf(file: Uint8Array): Format | null {
  const kind = kindOfBytes(file, DEFAULT_LIMITS);
  if (kind !== null) return FORMATS[kind];
  return isPdf(file) ? "pdf" : null;
}
const callsOf = (file: Uint8Array): Calls => SERVED[formatOf(file) ?? "word"] ?? WORD;

const notServed = (said: string): Refused => ({ ok: false, refused: [{ edit: null, code: "format_not_served", said }] });

/** What two files differ in, whoever made one of the other. */
export async function compare(old: Uint8Array, now: Uint8Array): Promise<DeckCompared | Refused> {
  const [a, b] = [formatOf(old), formatOf(now)];
  if (a !== b) return notServed("The two files are of different formats: compare takes two versions of one file.");
  return a === "deck" ? compareDeck(old, now) : notServed("Two decks are compared here, and no other format yet.");
}

/** Two versions of a file made into one: what `theirs` did to `base` goes onto `now`. */
export async function join(versions: Versions, options: JoinOptions): Promise<DeckJoined | Refused> {
  const formats = new Set([versions.base, versions.theirs, versions.now].map(formatOf));
  if (formats.size > 1) return notServed("The three files are of different formats: join takes three versions of one file.");
  return formats.has("deck") ? joinDeck(versions, options) : notServed("Two versions of a deck are joined here, and of no other format yet.");
}

/** A file's lines, in the order its folder has them, and its facts. */
export async function read(file: Uint8Array, options: ReadOptions = {}): Promise<Reading | Refused> {
  return callsOf(file).read(file, options);
}

export async function change(file: Uint8Array, edits: readonly Edit[], options: ChangeOptions): Promise<Changed | Refused> {
  return callsOf(file).change(file, edits, options);
}
