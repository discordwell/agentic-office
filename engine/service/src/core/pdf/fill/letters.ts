// Letters as they are drawn, whatever way the text writes them.

/**
 * Each letter with its accent as one, as typefaces hold them; joined letters (\ufb01) apart; and every kind of blank as
 * the plain one, which every typeface has.
 */
export const drawnLetters = (text: string): string =>
  text
    .normalize("NFC")
    .replace(/[\ufb00-\ufb06]/gu, (c) => c.normalize("NFKC"))
    .replace(/[\t\u00a0\u1680\u2000-\u200a\u202f\u205f\u3000]/gu, " ")
    .replace(/[\u00ad\u200b\u2060\ufeff]/gu, "");
