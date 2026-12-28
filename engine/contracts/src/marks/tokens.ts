// The ⟦…⟧ tokens of a text, each whole: a control's token quotes what stands in the control, another token among it, as
// the field of a source that Word's References puts in one, or a control within a control.

/** How many tokens deep one is read whole. */
const DEEP = 6;
const nested = (deep: number): string =>
  deep === 0 ? "⟦[^⟦⟧]*⟧" : `⟦[^⟦⟧]*(?:${nested(deep - 1)}[^⟦⟧]*)*⟧`;

/** A whole token, for a pattern that reads one among other things. */
export const TOKEN_SOURCE: string = nested(DEEP);
export const TOKENS: RegExp = new RegExp(TOKEN_SOURCE, "gu");
export const tokensIn = (text: string): string[] => text.match(TOKENS) ?? [];
