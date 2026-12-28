// What new text may hold: match notation only. An anchor, an XML tag or a search mark pasted from a result, or
// a stray ⟦ or ⟧, is refused with markup_in_text, unless the text is a folder's (`literal`,
// DocPolicy.literalText), where such words are the document's own, a name to fill in as «Name» or <Date> among them; a
// raw tab or line break is refused with the notation that means it.
import type { InputIssue, RefusalReason } from "@agentic-office/contracts";
import { TOKENS } from "@agentic-office/contracts/marks";

const ANCHOR = /\{[0-9a-hjkmnp-tv-z]{6}\}/u;
const XML = /<\/?[A-Za-z_][\w.-]*(?::[\w.-]+)?(?:\s[^<>]*)?\/?>/u;
/** The notation's own mark tags (contracts/src/marks TAGS), which a read prints and a write reads as marks. */
const MARK_TAG = /<\/?(?:u|sup|sub|b|i|s)>/gu;
const SEARCH_MARK = /«[^»]*»/u;

/** A tag of HTML's or of the file's own XML, which its writer meant for a mark: one that closes, or one of HTML's by its name. <Date> is none. */
const HTML =
  /<\/[A-Za-z][\w:.-]*\s*>|<[A-Za-z][\w:.-]*(?:\s[^<>]*)?\/>|<(?:a|abbr|b|big|blockquote|br|center|code|div|em|font|h[1-6]|hr|i|img|kbd|li|mark|ol|p|pre|s|small|span|strike|strong|sub|sup|table|tbody|td|th|thead|tr|u|ul|\w+:\w+)(?:\s[^<>]*)?>/u;

/**
 * Text whose words are a deck's own but for a tag of HTML's, or a line's name as one joined to the line above it brings
 * along, that the words before it, `given`, did not hold.
 */
export function tagIn(text: string, index: number, given: string): RefusalReason | null {
  const name = ANCHOR.exec(text);
  if (name !== null && !given.includes(name[0])) return { code: "markup_in_text", index, found: "anchor", at: name.index };
  const tag = HTML.exec(text.replace(MARK_TAG, (m) => " ".repeat(m.length)));
  return tag === null || given.includes(tag[0]) ? null : { code: "markup_in_text", index, found: "xml", at: tag.index };
}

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
  const bracket = atomsAllowed ? text.replace(TOKENS, (m) => " ".repeat(m.length)) : text;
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
  return null;
}
