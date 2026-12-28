// The text blocks of a draft as their lines print them, for the results that quote a block's text: a receipt's now
// line, a refusal's block now, the card's figures and the claim the turn check offers. Each quote is the line's text
// only when the arm shows marks; the fields the ledger and other readers compare keep match text.
import type { DocState, TextBlock } from "@agentic-office/contracts";
import { lineSlice, lineText } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import { bindAnchors, blocksOf } from "../../core/anchors/index.ts";
import { styleMarksOf } from "../../core/marks/index.ts";
import { viewOf } from "../../core/projection/index.ts";

export type MarkedBlock = Pick<TextBlock, "text" | "inline" | "styleMarks">;

/** The text blocks of a draft by anchor. */
type MarkedBlocks = Pick<ReadonlyMap<AnchorId, MarkedBlock>, "get">;

/** Every text block of the draft by anchor, with the marks its style gives. */
export function markedBlocks(state: DocState): MarkedBlocks {
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  const blocks = blocksOf(bound);
  return {
    get: (anchor) => {
      const b = blocks.get(anchor);
      if (b?.body.k !== "text") return undefined;
      const para = b.source.k === "p" ? b.source.para : null;
      return { text: b.body.text, inline: b.body.inline, styleMarks: styleMarksOf(bound.view.wdoc.sheet, para) };
    },
  };
}

/** A block's line text, or `plain` when the block is not text. */
export function lineOf(
  blocks: MarkedBlocks,
  anchor: AnchorId,
  plain: string,
): string {
  const b = blocks.get(anchor);
  return b === undefined ? plain : lineText(b);
}

/**
 * The whole line when it keeps at most `max` characters, else the longest start of it cut on match text, before a
 * space or failing that anywhere, and printed with its marks closed within `max`, so the kernel's phrase() takes it
 * whole and cuts no mark. `plain` when the block is not text or no longer reads as `plain`.
 */
export function linePhrase(
  blocks: MarkedBlocks,
  anchor: AnchorId,
  plain: string,
  max = 60,
): string {
  const b = blocks.get(anchor);
  if (b === undefined || b.text !== plain) return plain;
  const whole = lineText(b);
  if (whole.length <= max) return whole;
  const longest = (cuts: readonly number[]): string => {
    let best = "";
    for (const at of cuts) {
      const start = lineSlice(b, 0, at);
      if (start.length > max) break;
      best = start;
    }
    return best;
  };
  const ends = Array.from({ length: b.text.length }, (_, k) => k + 1);
  const words = longest(ends.filter((at) => b.text[at] === " "));
  if (words !== "") return words;
  const chars = longest(ends);
  return chars === "" ? whole : chars;
}

/** The first occurrence of `text` in a block, as its line prints it, or `text` when the block lacks it. */
export function quoteIn(
  blocks: MarkedBlocks,
  anchor: AnchorId,
  text: string,
): string {
  const b = blocks.get(anchor);
  const at = text === "" || b === undefined ? -1 : b.text.indexOf(text);
  return b === undefined || at < 0 ? text : lineSlice(b, at, at + text.length);
}
