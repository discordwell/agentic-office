// Where one line's words go on in the next: with a space between, or with none after a hyphen or a dash at the line's
// end. A hyphen between two letters may be the line's alone: it is left open for hyphens.ts to settle.
import type { InlineToken } from "@agentic-office/contracts";

/** A hyphen of which it is not yet known whose it is; in the file, one that shows only where a line ends at it. */
export const OPEN = "\u00ad";

/** How the words of a line go on in the next: apart, on, or on after a hyphen that may be the line's alone. */
export type Seam = "apart" | "on" | "open";

export function seamOf(end: string, next: string): Seam {
  if (!/[^\s\-\u2010\u2013\u2014][-\u00ad\u2010\u2013\u2014]$/u.test(end) || !/^[\p{L}\p{N}]/u.test(next)) return "apart";
  // "short- and long-term": the hyphen stands for a word still to come.
  if (/^(?:and|or|nor|und|oder|et|ou)(?:\s|$)|^to\s+\S+-/u.test(next)) return "apart";
  if (/[\u2013\u2014]$/u.test(end)) return "on";
  return (/\p{Ll}.$/u.test(end) && /^\p{Ll}/u.test(next)) || (/\p{Lu}{2}.$/u.test(end) && /^\p{Lu}{2}/u.test(next)) ? "open" : "on";
}

/** The words `a`, their last hyphen left open. */
export function leftOpen(a: readonly InlineToken[]): InlineToken[] {
  const last = a.at(-1);
  return last?.t === "text" ? [...a.slice(0, -1), { ...last, text: last.text.slice(0, -1) + OPEN }] : [...a];
}
