// A line split in two or more: the words a line's change took off its end are the new lines right after it, so its
// receipt line says they moved there, not that they were replaced by nothing, which reads as if the line lost its full
// stop when the change's words start at the stop between two sentences.
import type { ChangeLine, LineAt } from "@agentic-office/contracts/folder";

type TextLine = Extract<ChangeLine, { k: "text" }>;

/** The words that moved off the end of a text line to new lines, and the first and last of those lines. */
export interface MovedOff {
  readonly words: string;
  readonly to: number;
  readonly through: number;
}

const letters = (t: string): string => t.replace(/[^\p{L}\p{N}]/gu, "");

/**
 * The words `c` moved to the new lines that follow it, `next` being the change lines after it; null when its last
 * change put words in, or took out other words than those lines hold.
 */
export function movedOff(
  c: TextLine,
  next: readonly { readonly k: string; readonly at: LineAt; readonly text?: string }[],
): MovedOff | null {
  const last = c.spans.at(-1);
  if (last === undefined || last.now !== "" || last.whole === true) return null;
  const fresh: string[] = [];
  for (const n of next) {
    const fits = n.at.file === c.at.file && n.at.line === c.at.line + 1 + fresh.length;
    if (n.k !== "inserted" || n.text === undefined || !fits) break;
    fresh.push(n.text);
  }
  const words = fresh.join(" ");
  return fresh.length > 0 && letters(words) === letters(last.was) && letters(words) !== ""
    ? { words, to: c.at.line + 1, through: c.at.line + fresh.length }
    : null;
}
