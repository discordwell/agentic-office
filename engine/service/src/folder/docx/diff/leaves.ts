// A text's tokens as its links hold them: a note's mark can stand among a link's words, so whatever reads or takes out
// marks looks there too.
import type { InlineToken } from "@agentic-office/contracts";

/** The tokens in reading order, a link's own in its place. */
export const leaves = (tokens: readonly InlineToken[]): InlineToken[] =>
  tokens.flatMap((t) => (t.t === "link" ? leaves(t.children) : [t]));

/** The tokens each as `to` gives it, a link's own too; null takes one out, and a link left with none goes. */
export const mapLeaves = (
  tokens: readonly InlineToken[],
  to: (t: InlineToken) => InlineToken | null,
): InlineToken[] =>
  tokens.flatMap((t) => {
    if (t.t !== "link") return to(t) ?? [];
    const children = mapLeaves(t.children, to);
    return children.length === 0 && t.children.length > 0 ? [] : [{ ...t, children }];
  });
