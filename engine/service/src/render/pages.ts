// The pure rules of the render check: the base page of the first edited block, and which pages before it differ
// between a base's render and a draft's. Pages after the first edited page reflow, so they are not compared: this
// narrows "outside the edited pages" to the pages before. Every doubt resolves to an earlier first page, which
// compares fewer pages: a missed difference is quiet, a wrong one is a false statement.
import { flattenControls } from "../core/checks/index.ts";

/** A located block matches at least this much of its text's start, or all of a shorter text. */
export const STRONG = 16;
/** A text shorter than this is too likely to match elsewhere: such a block takes the page of the block before it. */
export const SHORTEST = 4;

/** Case, spacing, tabs (⇥), line breaks (↵), soft hyphens and compatibility forms (ligatures) differ between a
 * block's match text and a PDF's. */
export const normal = (text: string): string =>
  text
    .normalize("NFKC")
    .toLowerCase()
    .replace(/[\s\u00ad\u200b-\u200d\ufeff⇥↵]+/gu, "");

/** The words a PDF shows: a control reads as its words, and every other token (a note, a picture, a break) goes, so
 * that a match stops where the PDF shows something else. */
export function keyOf(text: string): string {
  let out = flattenControls(text);
  for (let before = ""; before !== out;) {
    before = out;
    out = out.replace(/⟦[^⟦⟧]*⟧/gu, "");
  }
  return normal(out);
}

/** Where the longest start of `key` that occurs at or after `from` first occurs, and its length. */
export function longestStart(
  stream: string,
  key: string,
  from: number,
): { at: number; length: number } | null {
  let lo = 0;
  let hi = key.length;
  while (lo < hi) {
    const mid = Math.ceil((lo + hi) / 2);
    if (stream.indexOf(key.slice(0, mid), from) >= 0) lo = mid;
    else hi = mid - 1;
  }
  return lo === 0 ? null : { at: stream.indexOf(key.slice(0, lo), from), length: lo };
}
