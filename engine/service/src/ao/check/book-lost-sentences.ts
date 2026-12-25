// Of a sheet put into another form (book-recast.ts), the sentences typed in a row of their own, "Receipts are in the
// shared drive, one folder per month.", whose words stand nowhere in the new workbook: a script that reads the rows of a
// table passes over them.
import { columnLetters } from "@agentic-office/types";
import { isFilled } from "../../core/regions/index.ts";
import type { SheetModel } from "../../core/sml/index.ts";
import { textOf } from "./book-things.ts";
import type { Thing } from "./things.ts";

/** Fewer words than this, or no stop at the end, is a title or a label. */
const WORDS = 6;
/** The share of its words in one text from which on that says the sentence. */
const SAID = 0.6;

const wordsOf = (text: string): string[] => text.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];

/** Those of `was` that no text of the new workbook, `texts`, says; under the name `home`. */
export function lostSentences(was: SheetModel, home: string, texts: () => readonly string[]): Thing[] {
  const alone = was.cells.rowNumbers().flatMap((r) => {
    const [c, ...more] = was.cells.row(r).filter(isFilled);
    const text = c === undefined || more.length > 0 || c.formula !== null || c.input.kind !== "text" ? "" : textOf(c).trim();
    return c !== undefined && /[.!?]$/u.test(text) && wordsOf(text).length >= WORDS ? [{ at: c.at, text }] : [];
  });
  if (alone.length === 0) return [];
  const now = texts().map((t) => new Set(wordsOf(t)));
  return alone
    .filter(({ text }) => { const words = wordsOf(text); return !now.some((t) => words.filter((w) => t.has(w)).length >= words.length * SAID); })
    .map(({ at, text }): Thing => ({ kind: "sentence", home, same: text, words: text, place: `at ${columnLetters(at.col)}${at.row}`, beside: [] }));
}
