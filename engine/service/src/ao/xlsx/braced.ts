// A formula typed as Excel shows an array formula, {=SUM(A2:A9*B2:B9)}, is that formula: one that needs to be entered as
// an array formula is, with braces or without them (core/sheet-ops/formula.ts).
const BRACED = /^\{\s*(=[^]*?)\s*\}(\s+→[^]*)?$/u;

/** The text without the braces round its formula; any other text as it is. */
export const unbraced = (s: string): string => s.replace(BRACED, "$1$2");
