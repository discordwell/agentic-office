// make, a copy to send: its tracked changes decided, its comments, what does not show, and the names and paths of those
// who made it out. What it took and what it left are what `check` finds in the file before and in the copy after, so
// that nothing is said to be out that is still there.
import { holdsOf } from "../check/index.ts";
import type { Held } from "../check/types.ts";
import { readDeck } from "../deck/read.ts";
import { openedFile } from "../file.ts";
import type { Format, Note, Refusal, Refused } from "../types.ts";
import { cleanBook } from "./copy-book.ts";
import { cleanDeck } from "./copy-deck.ts";
import type { Asked, Cleaned } from "./copy-office.ts";
import { cleanPdf } from "./copy-pdf.ts";
import { cleanWord } from "./copy-word.ts";
import type { CleanCopy, MadeCopy } from "./types.ts";

const CLEANED: Readonly<Record<Format, (file: Uint8Array, holds: readonly Held[], asked: Asked) => Promise<Cleaned | Refusal>>> = {
  word: async (file, _, asked) => {
    const opened = await openedFile(file);
    if (!opened.ok) throw new Error(opened.refused.said);
    return cleanWord(opened.file.doc, asked);
  },
  workbook: cleanBook,
  deck: async (file, holds, asked) => {
    const read = await readDeck(file, {});
    return cleanDeck(file, holds, read.ok ? read.facts.slides.length : 0, asked);
  },
  pdf: async (file, _, asked) => cleanPdf(file, asked),
};

/** What makes two of the things held the same one: all but where it stands, how many there are and what is said of it. */
const keyOf = ({ count: _, lines: __, pages: ___, said: ____, ...own }: Held): string => JSON.stringify(own);

export async function cleanCopy({ of, changes, keep = [], author, now = new Date() }: CleanCopy): Promise<MadeCopy | Refused> {
  const before = await holdsOf(of);
  if (!before.ok) return before;
  const { format, holds } = before;
  const cleaned = await CLEANED[format](of, holds, { changes, keep: new Set(keep), author: author ?? null, now });
  if ("code" in cleaned) return { ok: false, refused: [cleaned] };
  const { bytes, signed, hidden, notes: own = [] } = cleaned;
  const after = await holdsOf(bytes);
  if (!after.ok) throw new Error(`the copy does not read: ${after.refused[0]?.said}`);
  const still = new Set(after.holds.map(keyOf));
  const notes: Note[] = signed ? [{ code: "signature_left", line: null, said: "The file is signed, and the copy is not: a signature holds for the very bytes it was made on." }] : [];
  return { ok: true, format, file: bytes, took: holds.filter((h) => hidden?.went.has(h) === true || (hidden?.stay.has(h) !== true && !still.has(keyOf(h)))), left: after.holds, notes: [...notes, ...own] };
}
