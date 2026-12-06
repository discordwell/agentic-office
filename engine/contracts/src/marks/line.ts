// A block's text as the line prints it: its tokens in the notation, escaped as little as a strict reading allows,
// so every line the agent copies reads back as it was printed. A mark the paragraph style gives prints only where a
// word lacks it. A block without styleMarks was read with lineMarks off, and prints its match text.
import type { InlineToken, Mark, TextBlock } from "../projection.ts";
import { minimalEscapes } from "./escape.ts";
import { readInline } from "./parse.ts";
import { renderMarked } from "./render.ts";
import { breaksOf } from "./scan.ts";

type Marked = Pick<TextBlock, "text" | "inline" | "styleMarks">;

/**
 * A text that leaves a construct open reads as nothing, so no escape it needs comes off. A bare ¶ reads as a
 * paragraph break, as doc.edit reads it, so a pilcrow prints as \¶.
 */
function strict(text: string): string {
  const r = readInline(breaksOf(text));
  return r.unclosed !== null || r.stray !== null ? "\u0000" : JSON.stringify(r.tokens);
}

/** Tokens in the notation, the marks in `drop` left unprinted. */
export function markedText(tokens: readonly InlineToken[], drop: readonly Mark[]): string {
  return minimalEscapes(renderMarked(tokens, drop), strict);
}

/** The text runs that show a word, a link's included. */
function wordRuns(tokens: readonly InlineToken[]): { readonly marks: readonly Mark[] }[] {
  return tokens.flatMap((t) =>
    t.t === "link" ? wordRuns(t.children) : t.t === "text" && t.text.trim() !== "" ? [t] : [],
  );
}

/** The style's marks every word of the block carries: a bold heading style prints no **. */
export function dropOf(inline: readonly InlineToken[], styleMarks: readonly Mark[]): Mark[] {
  const runs = wordRuns(inline);
  return styleMarks.filter((m) => runs.every((r) => r.marks.includes(m)));
}

export function lineText(b: Marked): string {
  return b.styleMarks === undefined ? b.text : markedText(b.inline, dropOf(b.inline, b.styleMarks));
}

const lengthOf = (tokens: readonly InlineToken[]): number =>
  tokens.reduce(
    (n, t) =>
      n +
      (t.t === "text"
        ? t.text.length
        : t.t === "atom"
          ? t.token.length
          : t.t === "link"
            ? lengthOf(t.children)
            : 1),
    0,
  );

/** The tokens that show match-text offsets from..to, a text token cut where an end falls in it. */
export function sliceTokens(
  tokens: readonly InlineToken[],
  from: number,
  to: number,
): InlineToken[] {
  let at = 0;
  const walk = (list: readonly InlineToken[]): InlineToken[] => {
    const out: InlineToken[] = [];
    for (const t of list) {
      if (t.t === "link") {
        const kids = walk(t.children);
        if (kids.length > 0) out.push({ ...t, children: kids });
        continue;
      }
      const start = at;
      at += lengthOf([t]);
      if (at <= from || start >= to) continue;
      if (t.t !== "text") out.push(t);
      else {
        const text = t.text.slice(Math.max(0, from - start), Math.min(t.text.length, to - start));
        if (text !== "") out.push({ ...t, text });
      }
    }
    return out;
  };
  return walk(tokens);
}

/** Match-text offsets from..to of a block, as its line prints them: the whole block decides which marks it drops. */
export function lineSlice(b: Marked, from: number, to: number): string {
  if (b.styleMarks === undefined) return b.text.slice(from, to);
  return markedText(sliceTokens(b.inline, from, to), dropOf(b.inline, b.styleMarks));
}
