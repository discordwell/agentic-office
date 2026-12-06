// What new text may hold: match notation only. An anchor, an XML tag or a search mark pasted from a result, or
// a stray ⟦ or ⟧, is refused with markup_in_text, unless the text is a folder's (`literal`,
// DocPolicy.literalText), where such words are the document's own; a raw tab or line break is refused with the
// notation that means it.
import type { InputIssue, RefusalReason } from "@agentic-office/contracts";

/** The longest text one operation may write, in UTF-16 units. */
export const MAX_TEXT = 20_000;

const ANCHOR = /\{[0-9a-hjkmnp-tv-z]{6}\}/u;
const XML = /<\/?[A-Za-z_][\w.-]*(?::[\w.-]+)?(?:\s[^<>]*)?\/?>/u;
/** The notation's own mark tags (contracts/src/marks TAGS), which a read prints and a write reads as marks. */
const MARK_TAG = /<\/?(?:u|sup|sub|b|i|s)>/gu;
const SEARCH_MARK = /«[^»]*»/u;

/** An anchor, an XML tag or a search mark a result printed, pasted into new text. */
function pastedIn(text: string, index: number, given: string): RefusalReason | null {
  const anchor = ANCHOR.exec(text);
  if (anchor !== null) return { code: "markup_in_text", index, found: "anchor", at: anchor.index };
  const xml = XML.exec(text.replace(MARK_TAG, (m) => " ".repeat(m.length)));
  if (xml !== null) return { code: "markup_in_text", index, found: "xml", at: xml.index };
  const mark = SEARCH_MARK.exec(text);
  if (mark !== null && !given.includes(mark[0]))
    return { code: "markup_in_text", index, found: "search_mark", at: mark.index };
  return null;
}

/**
 * The refusal for text that holds markup, or null. `atomsAllowed` admits whole ⟦…⟧ tokens, which a replacement
 * carries over from its expect; a stray bracket is still markup.
 */
export function markupIn(
  text: string,
  index: number,
  path: string,
  atomsAllowed: boolean,
  given: string,
  literal = false,
): RefusalReason | null {
  const pasted = literal ? null : pastedIn(text, index, given);
  if (pasted !== null) return pasted;
  const bracket = atomsAllowed ? text.replace(/⟦[^⟦⟧]*⟧/gu, (m) => " ".repeat(m.length)) : text;
  const stray = literal ? -1 : bracket.search(/[⟦⟧]/u);
  if (stray >= 0) return { code: "markup_in_text", index, found: "atom_token", at: stray };
  const raw = /[\t\n\r]/u.exec(text);
  if (raw !== null) {
    const issue: InputIssue = {
      path,
      problem: `a raw ${raw[0] === "\t" ? "tab" : "line break"} at ${raw.index}`,
      expected: "⇥ for a tab and ↵ for a line break",
      didYouMean: text.replaceAll("\t", "⇥").replace(/\r\n|\r|\n/gu, "↵"),
    };
    return { code: "invalid_input", issues: [issue] };
  }
  if (text.length > MAX_TEXT)
    return { code: "limit_exceeded", limit: "text_length", max: MAX_TEXT, got: text.length };
  return null;
}
