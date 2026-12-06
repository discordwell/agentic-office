// What the renderer's tests share: a text block written by hand, the per-character comparison (chars.ts, written apart
// from the renderer), and the check for needless escapes.
import type { InlineToken, TextBlock } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { ESCAPABLE, tokensMatchText } from "@agentic-office/contracts/marks";

export { charsOf, type Char } from "./chars.ts";

/** Each backslash of `text` that the reading does not need: taking it off alone leaves `read` as it was. */
export function needlessEscapes(text: string, read: (text: string) => string): string[] {
  const want = read(text);
  const out: string[] = [];
  for (let i = 0; i < text.length; i++) {
    if (text[i] !== "\\" || !ESCAPABLE.has(text[i + 1] ?? "")) continue;
    if (read(text.slice(0, i) + text.slice(i + 1)) === want)
      out.push(`needless \\${text[i + 1] ?? ""} at ${i} of ${text}`);
    i++;
  }
  return out;
}

export function textBlock(
  anchor: string,
  inline: readonly InlineToken[],
  over: Partial<TextBlock> = {},
): TextBlock {
  return {
    anchor: anchor as AnchorId,
    scope: "body",
    ordinal: 1,
    place: { under: null, nth: 1 },
    editable: { edit: true },
    kind: "paragraph",
    text: tokensMatchText(inline),
    inline,
    style: "Normal",
    headingLevel: null,
    list: null,
    inCell: null,
    facts: [],
    pending: [],
    comments: [],
    ...over,
  };
}
