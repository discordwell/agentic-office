// Finding text in a block's match text: every occurrence, overlapping ones included, so every span of the text
// is some occurrence of its own text; and where the atom tokens sit, since a span may hold an atom whole but
// never cut one.
import type { InlineToken } from "@agentic-office/contracts";

export interface Span {
  readonly from: number;
  readonly to: number;
}

/** The start of every occurrence of needle in haystack, overlapping ones included. An empty needle has none. */
export function occurrences(haystack: string, needle: string): number[] {
  const out: number[] = [];
  if (needle === "") return out;
  for (let at = haystack.indexOf(needle); at !== -1; at = haystack.indexOf(needle, at + 1))
    out.push(at);
  return out;
}

/** The text of tokens as the match text shows them. */
export function tokensText(inline: readonly InlineToken[]): string {
  return inline
    .map((t) => {
      switch (t.t) {
        case "text":
          return t.text;
        case "tab":
          return "⇥";
        case "line_break":
          return "↵";
        case "link":
          return tokensText(t.children);
        case "atom":
          return t.token;
      }
    })
    .join("");
}

/** Where each atom token sits in the match text. */
export function atomSpans(inline: readonly InlineToken[]): Span[] {
  const out: Span[] = [];
  let at = 0;
  const visit = (tokens: readonly InlineToken[]): void => {
    for (const t of tokens) {
      if (t.t === "link") {
        visit(t.children);
        continue;
      }
      const length = t.t === "text" ? t.text.length : t.t === "atom" ? t.token.length : 1;
      if (t.t === "atom") out.push({ from: at, to: at + length });
      at += length;
    }
  };
  visit(inline);
  return out;
}

/** True when the span starts or ends inside an atom token. */
export function cutsAtom(atoms: readonly Span[], span: Span): boolean {
  return atoms.some(
    (a) => (span.from > a.from && span.from < a.to) || (span.to > a.from && span.to < a.to),
  );
}

export type Resolved =
  | { readonly ok: true; readonly span: Span; readonly occurrence: number; readonly of: number }
  | {
      readonly ok: false;
      readonly why: "not_found" | "ambiguous" | "no_such_occurrence";
      readonly of: number;
    };

/**
 * The span of `expect` in the match text, exactly as given: the occurrence-th one (from 1), or the only one when
 * occurrence is left out. Folding look-alikes before the match is the writer's step, not this one.
 */
export function resolveSpan(text: string, expect: string, occurrence?: number): Resolved {
  const starts = occurrences(text, expect);
  const of = starts.length;
  if (of === 0) return { ok: false, why: "not_found", of };
  if (occurrence === undefined && of > 1) return { ok: false, why: "ambiguous", of };
  const n = occurrence ?? 1;
  const from = starts[n - 1];
  if (from === undefined) return { ok: false, why: "no_such_occurrence", of };
  return { ok: true, span: { from, to: from + expect.length }, occurrence: n, of };
}

/** One token's share of a span: the token's path in the inline tree and the offsets inside its text. */
export interface TokenSlice {
  readonly path: readonly number[];
  readonly from: number;
  readonly to: number;
  /** True when the slice is the whole token. */
  readonly whole: boolean;
}

/** The tokens a span covers, in order, each with the part of its shown text inside the span. */
export function sliceTokens(inline: readonly InlineToken[], span: Span): TokenSlice[] {
  const out: TokenSlice[] = [];
  let at = 0;
  const visit = (tokens: readonly InlineToken[], prefix: readonly number[]): void => {
    tokens.forEach((t, i) => {
      if (t.t === "link") {
        visit(t.children, [...prefix, i]);
        return;
      }
      const length = t.t === "text" ? t.text.length : t.t === "atom" ? t.token.length : 1;
      const from = Math.max(span.from, at) - at;
      const to = Math.min(span.to, at + length) - at;
      if (to > from)
        out.push({ path: [...prefix, i], from, to, whole: from === 0 && to === length });
      at += length;
    });
  };
  visit(inline, []);
  return out;
}
