// Writing and streaming markers by the same grammar the parser reads, so no feature keeps a second copy of it.
import { scanBlocks } from "./blocks.ts";
import { isHandle } from "./handle.ts";
import { codeSpans, inside } from "./inline.ts";
import type { Handle } from "./types.ts";

/**
 * A marker for these handles, with a pin quote when there is one handle and exact words to assert. The quote is
 * written in straight quotes, or in curly ones when it holds a straight quote.
 */
export function formatMarker(handles: readonly Handle[], pinQuote?: string): string {
  if (handles.length === 0) throw new RangeError("a marker cites at least one handle");
  for (const handle of handles)
    if (!isHandle(handle)) throw new RangeError(`${String(handle)} is not a handle`);
  if (pinQuote === undefined) return `[^${handles.join(",")}]`;
  if (handles.length !== 1) throw new RangeError("a pin quote goes with one handle");
  if (pinQuote.trim() === "" || /[\r\n]/.test(pinQuote)) {
    throw new RangeError("a pin quote is words on one line");
  }
  if (!pinQuote.includes('"')) return `[^${handles[0] as string} "${pinQuote}"]`;
  if (pinQuote.includes("”"))
    throw new RangeError("a pin quote cannot hold both kinds of closing quote");
  return `[^${handles[0] as string} “${pinQuote}”]`;
}

// Every prefix of a marker that the grammar could still complete: "[", "[^", "[^S1", "[^S1,", "[^S1 \"some wo".
const PREFIX =
  /\[(?:\^(?:S(?:[1-9][0-9]{0,8}(?:[ \t]*,[ \t]*(?:S(?:[1-9][0-9]{0,8})?)?)*(?:[ \t]+(?:"[^"\n\r]*|“[^”\n\r]*)?)?)?)?)?$/;

/**
 * Where a marker starts that the end of a streaming text has not closed yet, or null. A renderer holds the text
 * from there as plain text until the marker closes, so a half-typed marker never shows as raw brackets and then
 * jumps. A bracket inside code is not one.
 */
export function pendingMarker(text: string): number | null {
  const lineStart = Math.max(text.lastIndexOf("\n"), text.lastIndexOf("\r")) + 1;
  for (
    let at = text.lastIndexOf("[", text.length - 1);
    at >= lineStart;
    at = text.lastIndexOf("[", at - 1)
  ) {
    if (!PREFIX.test(text.slice(at))) continue;
    const block = scanBlocks(text).find((b) => b.segments.some((s) => at >= s.start && at < s.end));
    if (block === undefined || inside(codeSpans(text, block), at)) return null;
    return at;
  }
  return null;
}
