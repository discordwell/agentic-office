// The tokens of the form fields that take words, a content control's or an older field's, and the words in their quotes.
// An older drop-down that shows none has no quotes.
const FORM = /^⟦(?:control "(.*)"|field FORM(?:TEXT|DROPDOWN)(?:: "(.*)")?)⟧$/su;
const TOKENS = /⟦(?:[^⟦⟧]|⟦[^⟦⟧]*⟧)*⟧/gu;

/** An older text field with no words, or with blanks alone. */
const BLANK = /^⟦field FORMTEXT(?:: "\s*")?⟧$/u;

/**
 * A token as a line shows it and as a typed one is read: an older text field that holds nothing has empty quotes, to
 * write its value between. Word fills such a field with en spaces, which look like spaces and match none typed.
 */
export const shownForm = (token: string): string => (BLANK.test(token) ? '⟦field FORMTEXT: ""⟧' : token);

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

/** The page number a page reference's token shows; null for any other token, and for one that shows none. */
export const pageShown = (token: string): string | null =>
  /^⟦field PAGEREF(?: [^:"⟦⟧]*)?: "\s*([\p{L}\d][\p{L}\d.–-]{0,11})\s*"⟧$/u.exec(token)?.[1] ?? null;

/** The tokens of the numbers of captions in a text, each with its field, "SEQ" or its whole code, and what it shows. */
export const CAPTION_NUMBERS: RegExp = /⟦field (SEQ(?: [^⟦⟧]*?)?): "([^"⟦⟧]*)"⟧/gu;
/** The same of the chapter's number before it, the "2" of "Figure 2-1". */
export const CHAPTER_NUMBERS: RegExp = /⟦field (STYLEREF(?: [^⟦⟧]*?)?): "((?:\d+|\p{Lu})(?:[.-]\d+)*)"⟧/gu;

/** The field and the number of the token of a caption's number, or of its chapter's; null for any other token. */
export function captionNumber(token: string): { readonly field: string; readonly shown: string } | null {
  const [m, ...others] = [...token.matchAll(CAPTION_NUMBERS), ...token.matchAll(CHAPTER_NUMBERS)];
  return m === undefined || others.length > 0 || m[0] !== token ? null : { field: m[1] ?? "", shown: m[2] ?? "" };
}

const LEAD = new RegExp(
  `^(\\p{L}[\\p{L}\\p{M}.]*[ \\u00a0])(?:${CHAPTER_NUMBERS.source}([-–—.:]))?${CAPTION_NUMBERS.source}`,
  "u",
);

/** What a caption starts with: its label, "Figure "; with its numbers as they show, "Figure 2-1"; and as its text has them. */
export interface CaptionLead {
  readonly label: string;
  readonly shown: string;
  readonly held: string;
}

/** The label and number that a caption's text starts with; null for a text that starts with none. */
export function captionLead(text: string): CaptionLead | null {
  const [held, label = "", , chapter = "", sign = "", , number = ""] = LEAD.exec(text) ?? [];
  return held === undefined ? null : { label, shown: `${label}${chapter}${sign}${number}`, held };
}

/** Where these words stand in a line's text outside its tokens, in order. */
export function wordPlaces(text: string, words: string): number[] {
  const plain = text.replace(TOKENS, (t) => "\uFFFC".repeat(t.length));
  const out: number[] = [];
  for (let at = plain.indexOf(words); at >= 0 && words !== ""; at = plain.indexOf(words, at + 1)) out.push(at);
  return out;
}

/** The form fields' tokens of a line's text, each with the place it starts at, in order. */
export const formPlaces = (text: string): { readonly token: string; readonly at: number }[] =>
  [...text.matchAll(TOKENS)].flatMap((m) => (isForm(m[0]) ? [{ token: m[0], at: m.index }] : []));
