// What the document itself protects in a header or footer: every one, when it restricts editing (Word's Restrict
// Editing), and one that holds only pictures or drawings, such as a letterhead. Policy may protect more (policy.ts);
// these hold under every policy.
import type { InlineToken, ProtectedPart } from "@agentic-office/contracts";
import type { StoryScope } from "@agentic-office/types";
import type { WDoc } from "../wml/index.ts";
import type { ViewBlock } from "./model.ts";

const DRAWN: ReadonlySet<string> = new Set(["drawing.floating", "textbox"]);

/** Whether tokens hold words or a content control, and whether they hold a picture. */
function scan(tokens: readonly InlineToken[], seen: { words: boolean; drawn: boolean }): void {
  for (const t of tokens) {
    if (t.t === "text" && t.text.trim() !== "") seen.words = true;
    if (t.t === "atom" && t.atom === "picture") seen.drawn = true;
    // A field to fill in is no part of a letterhead.
    if (t.t === "atom" && t.atom === "control") seen.words = true;
    if (t.t === "link") scan(t.children, seen);
  }
}

/** A story with no words or controls of its own and at least one picture, floating drawing or text box. */
function onlyDrawn(blocks: readonly ViewBlock[]): boolean {
  const seen = { words: false, drawn: false };
  for (const b of blocks) {
    if (b.body.k === "opaque" && DRAWN.has(b.body.construct)) seen.drawn = true;
    if (b.body.k === "text") scan(b.body.inline, seen);
  }
  return seen.drawn && !seen.words;
}

export function storyLock(
  scope: StoryScope,
  wdoc: WDoc,
  blocks: readonly ViewBlock[],
): ProtectedPart | null {
  if (!scope.startsWith("hdr") && !scope.startsWith("ftr")) return null;
  if (wdoc.restricted) return "restricted_editing";
  return onlyDrawn(blocks) ? "letterhead" : null;
}
