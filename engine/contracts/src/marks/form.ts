// The tokens of the form fields that take words, a content control's or an older field's, and the words in their quotes.
// An older field that shows none has no quotes.
const FORM = /^⟦(?:control "(.*)"|field FORM(?:TEXT|DROPDOWN)(?:: "(.*)")?)⟧$/su;
const TOKENS = /⟦(?:[^⟦⟧]|⟦[^⟦⟧]*⟧)*⟧/gu;

export const isForm = (token: string): boolean => FORM.test(token);

/** The words a form field's token holds between its quotes. */
export function formText(token: string): string {
  const m = FORM.exec(token);
  return m?.[1] ?? m?.[2] ?? "";
}

/** The field's token with these words between its quotes. */
export const withFormText = (token: string, words: string): string =>
  token.startsWith("⟦control ") ? `⟦control "${words}"⟧` : `${formKind(token)}: "${words}"⟧`;

/** The kind of field a token is, which a fill keeps: all of it before its words. */
export const formKind = (token: string): string => token.slice(0, token.search(/[:"⟧]/u)).trim();

/** The words a cross-reference's token shows, "" for none; null for any other token. */
export const refShown = (token: string): string | null =>
  /^⟦field REF(?=[ :⟧])/u.test(token) ? (/: "([^⟦⟧]*)"⟧$/su.exec(token)?.[1] ?? "").trim() : null;

/** The form fields' tokens of a line's text, each with the place it starts at, in order. */
export const formPlaces = (text: string): { readonly token: string; readonly at: number }[] =>
  [...text.matchAll(TOKENS)].flatMap((m) => (isForm(m[0]) ? [{ token: m[0], at: m.index }] : []));
