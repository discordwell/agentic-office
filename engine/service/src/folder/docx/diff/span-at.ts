// Where an operation on words of a line names them: their text, and which of its hits in the line they are.
import { foldMap } from "@agentic-office/contracts/fold";
import type { AnchorId, SpanRef } from "@agentic-office/types";

/** The 1-based occurrence of the words at `from` among their matches in `text`, folded; absent when they occur once. */
function occurrence(text: string, words: string, from: number): { occurrence?: number } {
  const hay = foldMap(text).folded;
  const needle = foldMap(words).folded;
  let n = 0;
  let mine = 1;
  for (let at = hay.indexOf(needle); at >= 0; at = hay.indexOf(needle, at + 1)) {
    n++;
    if (at < from) mine = n + 1;
  }
  return n > 1 ? { occurrence: Math.min(mine, n) } : {};
}

/**
 * Where a format names its words, `from` its offset in the text: the span's own characters exactly where it starts or
 * ends with a space or holds only spaces, so the spaces inside a marked span get the mark with its words.
 */
export function spanAt(anchor: AnchorId, text: string, raw: string, from: number): SpanRef {
  const words = raw.trim();
  if (words === raw) return { anchor, expect: words, ...occurrence(text, words, from) };
  const hits: number[] = [];
  for (let at = text.indexOf(raw); at >= 0; at = text.indexOf(raw, at + 1)) hits.push(at);
  const mine = hits.indexOf(from) + 1;
  return { anchor, expect: raw, exact: true, ...(hits.length > 1 ? { occurrence: mine } : {}) };
}
