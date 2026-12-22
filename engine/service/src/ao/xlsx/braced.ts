// A formula typed as Excel shows an array formula, {=SUM(A2:A9*B2:B9)}, is that formula: one that needs to be entered as
// an array formula is, with braces or without them (core/sheet-ops/formula.ts). And one typed after a = of its own, as
// "= =A2" and "==A2", is the formula after it.
const BRACED = /^\{\s*(=[^]*?)\s*\}(\s+→[^]*)?$/u;
const TWO_SIGNS = /^=\s*(?:=\s*)+(?=\S)/u;

/** The text without the braces round its formula; any other text as it is. */
export const unbraced = (s: string): string => s.replace(BRACED, "$1$2");

/** A cell's text as typed, its formula without braces round it and with one = before it. */
export const formulaTyped = (s: string): string => unbraced(s).replace(TWO_SIGNS, "=");
