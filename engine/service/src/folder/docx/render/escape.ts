// The cut of a long line into `more` lines. The escape rule is the notation's, in
// @agentic-office/contracts/marks.

/** The most characters a line's text holds before the rest goes on `more` lines. */
export const MORE_AFTER = 1800;

const SENTENCE_END = /[.!?…]["'”’)\]]*$/u;

/** Where to cut `text` at or before `limit` characters: a space after a sentence's end, else any space, else -1. */
function cutAt(chars: readonly string[], limit: number): number {
  let space = -1;
  for (let i = Math.min(limit, chars.length - 1); i > 0; i--) {
    if (chars[i] !== " ") continue;
    if (SENTENCE_END.test(chars.slice(Math.max(0, i - 8), i).join(""))) return i;
    if (space < 0) space = i;
  }
  return space;
}

/**
 * A line's text as its pieces, each at most MORE_AFTER characters where a space allows: the first piece stays on
 * the block's line and each other on a `{anchor}+ ` line. Joined with one space, the pieces are the text again.
 */
export function cutMore(text: string): string[] {
  if (text.length <= MORE_AFTER) return [text];
  const pieces: string[] = [];
  let rest = Array.from(text);
  while (rest.length > MORE_AFTER) {
    const at = cutAt(rest, MORE_AFTER);
    if (at < 0) break;
    pieces.push(rest.slice(0, at).join(""));
    rest = rest.slice(at + 1);
  }
  pieces.push(rest.join(""));
  return pieces;
}
