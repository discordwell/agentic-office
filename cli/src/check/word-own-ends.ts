// The pages of a file that Word itself laid out last, with no older file to go by: its owner saw them end where Word ended
// them, and what LibreOffice draws is a fault of theirs only where it ends them at the same words.
import { norm } from "../page-lines.ts";
import type { Laid, PageNote } from "../page-note.ts";

/** Fewer letters than this stand at the head of many a page, and this many tell one. */
const LEAST = 4;
const PROBE = 20;
/** A list's number or mark, which a page draws before the words, is no longer than this. */
const LABEL = 8;

/** The notes on pages that start, and whose next one starts, where Word's do; `starts`: the first words of Word's pages. */
export function asWordEnds(notes: readonly PageNote[], { pages, lines, placing }: Laid, starts: readonly string[]): PageNote[] {
  const own = starts.map((w) => norm(w).slice(0, PROBE)).filter((w) => w.length >= LEAST);
  const same = (page: number): boolean => {
    const k = pages.findIndex((p) => p.page === page);
    if (k < 1) return true;
    const body = (pages[k]?.lines ?? []).flatMap((text, i) => (placing.body[k]?.[i] === true ? [{ text, head: lines[placing.of[k]?.[i] ?? -1]?.head === true }] : []));
    // A table's first row is drawn again over the rows a page starts with, which Word's mark does not count.
    const tops = [body, body.slice(body.findIndex((l) => !l.head))].map((ls) => norm(ls.slice(0, 2).map((l) => l.text).join(" ")));
    return own.some((w) => tops.some((t) => t.slice(0, LABEL + w.length).includes(w)));
  };
  return notes.filter((n) => same(n.page) && same(n.page + 1));
}
