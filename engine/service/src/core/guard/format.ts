// What a format write declares about its block (doc.format), checked on the reopened draft: the style name it
// shows, its list and level, each mark set on every text token of the formatted span, and the spacing a paragraph
// format set on the block or its style.
import type { FormatEffect, InlineToken, Mark } from "@agentic-office/contracts";
import type { ViewBlock } from "../projection/model.ts";
import { sliceTokens } from "../projection/span.ts";
import {
  holds,
  mergePara,
  ownLeft,
  paragraphStyleName,
  styleParaProps,
  type StyleSheet,
} from "../styles/index.ts";

function tokenAt(inline: readonly InlineToken[], path: readonly number[]): InlineToken | undefined {
  let tokens = inline;
  let token: InlineToken | undefined;
  for (const i of path) {
    token = tokens[i];
    tokens = token?.t === "link" ? token.children : [];
  }
  return token;
}

/** Why the block, or its style for `toStyle`, lacks the spacing a paragraph format declared, or null. */
function spacingProblem(f: FormatEffect, b: ViewBlock, sheet: StyleSheet): string | null {
  if (f.paragraph === undefined || b.source.k !== "p") return null;
  const para = b.source.para;
  const styled = styleParaProps(sheet, f.paragraph.ofStyle ?? para.styleId);
  const own = f.paragraph.toStyle === true ? null : para.para;
  const now = own === null ? styled : mergePara(styled, own);
  return holds(now, f.paragraph) && (own === null || !ownLeft(own, f.paragraph))
    ? null
    : `spacing is ${JSON.stringify(now)}`;
}

/** Why the block does not show what the format declared, or null when it does. */
export function formatProblem(f: FormatEffect, b: ViewBlock, sheet: StyleSheet): string | null {
  const body = b.body;
  if (body.k !== "text") return "a formatted block is no text block";
  const spacing = spacingProblem(f, b, sheet);
  if (spacing !== null) return spacing;
  // A cell paragraph's view shows its table's style (projection.ts); a format declares the paragraph's own.
  const style = b.source.k === "p" ? paragraphStyleName(sheet, b.source.para.styleId) : body.style;
  if (f.style !== undefined && style !== f.style) return `style is ${style}, not ${f.style}`;
  if (f.list !== undefined) {
    const got = body.list === null ? "none" : `${body.list.listId}/${body.list.level}`;
    const want = f.list === null ? "none" : `${f.list.listId}/${f.list.level}`;
    if (got !== want) return `list is ${got}, not ${want}`;
  }
  if (f.span === undefined || f.marks === undefined) return null;
  for (const slice of sliceTokens(body.inline, f.span)) {
    const token = tokenAt(body.inline, slice.path);
    if (token?.t !== "text") continue;
    for (const [mark, on] of Object.entries(f.marks) as [Mark, boolean][])
      if (token.marks.includes(mark) !== on)
        return `"${token.text.slice(slice.from, slice.to)}" ${on ? "lacks" : "has"} ${mark}`;
  }
  return null;
}
