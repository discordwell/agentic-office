// make, a copy to send: its tracked changes decided, its comments, hidden words, and the names and paths of those who
// made it out. What it took and what it left are what `check` finds in the file before and in the copy after, so that
// nothing is said to be out that is still there.
import type { Held } from "../check/types.ts";
import { wordHolds } from "../check/word.ts";
import { openedFile } from "../file.ts";
import type { Note, Refused } from "../types.ts";
import { cleanWord } from "./copy-word.ts";
import type { CleanCopy, MadeCopy } from "./types.ts";

/** What makes two of the things held the same one: all but where it stands, how many there are and what is said of it. */
const keyOf = ({ count: _, lines: __, said: ___, ...own }: Held): string => JSON.stringify(own);

export async function cleanCopy({ of, changes, keep = [], author, now = new Date() }: CleanCopy): Promise<MadeCopy | Refused> {
  const given = await openedFile(of);
  if (!given.ok) return { ok: false, refused: [given.refused] };
  const before = await wordHolds(given.file);
  const { bytes, signed } = cleanWord(given.file.doc, { changes, keep: new Set(keep), author: author ?? null, now });
  const made = await openedFile(bytes);
  if (!made.ok) throw new Error(`the copy does not read: ${made.refused.said}`);
  const left = await wordHolds(made.file);
  const still = new Set(left.map(keyOf));
  const notes: Note[] = signed ? [{ code: "signature_left", line: null, said: "The file is signed, and the copy is not: a signature holds for the very bytes it was made on." }] : [];
  return { ok: true, format: "word", file: bytes, took: before.filter((h) => !still.has(keyOf(h))), left, notes };
}
