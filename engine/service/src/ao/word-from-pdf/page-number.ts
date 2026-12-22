// A page's number as a PDF prints it: alone ("7", "- 7 -", "iv", "3/12", "2-14") or after a word for a page ("Page 3 of
// 12", "Seite 3"), with whatever other words stand beside it. Any other word and a number ("Chapter 3", "Week 21",
// "Invoice 1041") is no page number by its words, though the number may step with the pages.

export interface NumberForm {
  /** The words before the number and after it, as printed. */
  readonly before: string;
  readonly after: string;
  readonly value: number;
  readonly roman: boolean;
  /** The count of pages printed after it, "12" in "3 of 12", and the words between the two and after. */
  readonly total: { readonly between: string; readonly value: number; readonly after: string } | null;
  /** Its words name a page. */
  readonly worded: boolean;
  /** A section's number and the page's in it, "2-14", which no one count of pages gives. */
  readonly parted: boolean;
}

/** Words for a page in the languages a Word or PDF writer puts beside its number. */
const PAGE_WORD =
  "pages?|pg\\.?|pp?\\.|seite|s\\.|bladzijde|blz\\.?|página|pagina|pág\\.?|pag\\.?|side|sida|sid\\.|sivu|strona|str\\.?|strana|oldal|stran|lk|sayfa|страница|стр\\.?|σελίδα|עמוד|עמ['׳]|صفحة|الصفحة|ص\\.?";
const OF = "\\s*(?:/|(?<!\\p{L})(?:of|von|van|de|di|sur|av|af|z|из|מתוך|من)(?!\\p{L}))\\s*";
const WORDED = new RegExp(`^(.*?(?<![\\p{L}\\p{N}])(?:${PAGE_WORD})\\s*)(\\d{1,4}|[ivxlc]{1,7})(?![\\p{L}\\p{N}])(.*)$`, "iu");
const BARE = /^([-–—(|[•·\s]*)(\d{1,4}|[ivxlc]{1,7}|[IVXLC]{1,7})([-–—)|\]•·\s]*)$/u;
const COUNTED = new RegExp(`^([-–—(|[\\s]*)(\\d{1,4})(${OF}\\d{1,4}[-–—)|\\]\\s]*)$`, "iu");
const PARTED = /^([-–—\s]*(?:\d{1,3}|[A-Z])[-–])(\d{1,4})([-–—\s]*)$/u;
const TOTAL = new RegExp(`^(${OF})(\\d{1,4})(?![\\p{L}\\p{N}])(.*)$`, "iu");

const ROMAN: Readonly<Record<string, number>> = { i: 1, v: 5, x: 10, l: 50, c: 100 };

/** A roman numeral's value; null where its letters make none, as "vic". */
function romanValue(text: string): number | null {
  const each = [...text.toLowerCase()].map((c) => ROMAN[c] ?? 0);
  const value = each.reduce((n, v, k) => n + (v < (each[k + 1] ?? 0) ? -v : v), 0);
  return /^c{0,3}(?:xc|xl|l?x{0,3})(?:ix|iv|v?i{0,3})$/iu.test(text) && value > 0 ? value : null;
}

/** The page number a line's words are, or hold after a word for a page; null for none. */
export function numberForm(text: string): NumberForm | null {
  const t = text.trim();
  const worded = WORDED.exec(t);
  const parted = worded === null ? PARTED.exec(t) : null;
  const m = worded ?? COUNTED.exec(t) ?? BARE.exec(t) ?? parted;
  if (m === null) return null;
  const [, before = "", digits = "", after = ""] = m;
  const roman = !/^\d/u.test(digits);
  const value = roman ? romanValue(digits) : Number(digits);
  if (value === null) return null;
  const of = TOTAL.exec(after);
  // "On page 3 of the book the boat is named": words that go on after the number make a sentence of it.
  if (worded !== null && /^\s+\p{Ll}+\s+\S/u.test(of?.[3] ?? after)) return null;
  const total = of === null ? null : { between: of[1] ?? "", value: Number(of[2]), after: of[3] ?? "" };
  return { before, after, value, roman, total, worded: worded !== null, parted: parted !== null && m === parted };
}
