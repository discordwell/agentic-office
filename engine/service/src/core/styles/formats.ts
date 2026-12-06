// List label text by number format (ECMA-376 Part 1 17.18.59 ST_NumberFormat). A format is computed only where a public
// source defines its text; every other value gives null, which the projection prints as "label not computed". Each
// rule names its source. bullet is the counter's: it shows the level's text.
import { englishCardinal, englishOrdinal, ordinalSuffix } from "./spellout.ts";

const ROMAN: readonly (readonly [number, string])[] = [
  [1000, "m"],
  [900, "cm"],
  [500, "d"],
  [400, "cd"],
  [100, "c"],
  [90, "xc"],
  [50, "l"],
  [40, "xl"],
  [10, "x"],
  [9, "ix"],
  [5, "v"],
  [4, "iv"],
  [1, "i"],
];

/** Roman numerals in subtractive notation, 1 to 3,999: the range that notation writes without overlines. */
function roman(n: number): string | null {
  if (n < 1 || n > 3999) return null;
  let out = "";
  let rest = n;
  for (const [value, digits] of ROMAN) {
    while (rest >= value) {
      out += digits;
      rest -= value;
    }
  }
  return out;
}

/** 17.18.59 lowerLetter: a to z for 1 to 26, then the same letters repeated, aa to zz, aaa (not base 26). */
function letters(n: number): string | null {
  if (n < 1) return null;
  const letter = String.fromCharCode(0x61 + ((n - 1) % 26));
  return letter.repeat(Math.floor((n - 1) / 26) + 1);
}

/** Each digit as its Unicode full-width form (U+FF10 to U+FF19), the double-byte Arabic numerals of 17.18.59. */
function fullWidth(n: number): string {
  return String(n)
    .split("")
    .map((d) => String.fromCharCode(0xff10 + Number(d)))
    .join("");
}

/**
 * An enclosed number for 1 to 20 from its Unicode block (U+2460 circled, U+2474 parenthesized, U+2488 with a full
 * stop); from 21 the non-enclosed equivalent, which 17.18.59 allows ("the numbers may be replaced with non-enclosed
 * equivalents") and which Unicode has no single character for in the two last forms.
 */
function enclosed(n: number, first: number, plain: (n: number) => string): string | null {
  if (n < 1) return null;
  return n <= 20 ? String.fromCodePoint(first + n - 1) : plain(n);
}

/** English: the language tag's primary subtag is "en" (BCP 47). */
export function isEnglish(lang: string | null): boolean {
  return lang !== null && /^en(-|$)/iu.test(lang);
}

const capital = (s: string | null): string | null =>
  s === null ? null : s.charAt(0).toUpperCase() + s.slice(1);

/** The formats whose words need the run's language, computed only for English. */
export const WORD_FORMATS: readonly string[] = ["ordinal", "cardinalText", "ordinalText"];

const DIGITS: Readonly<Record<string, (n: number) => string | null>> = {
  decimal: (n) => (n >= 0 ? String(n) : null),
  // 17.18.59: "single-byte Arabic numbering".
  decimalHalfWidth: (n) => (n >= 0 ? String(n) : null),
  decimalFullWidth: (n) => (n >= 0 ? fullWidth(n) : null),
  decimalFullWidth2: (n) => (n >= 0 ? fullWidth(n) : null),
  // 17.18.59: "Arabic numbering with a zero added to numbers one through nine".
  decimalZero: (n) => (n >= 1 && n <= 9 ? `0${n}` : n >= 0 ? String(n) : null),
  lowerRoman: roman,
  upperRoman: (n) => roman(n)?.toUpperCase() ?? null,
  lowerLetter: letters,
  upperLetter: (n) => letters(n)?.toUpperCase() ?? null,
  decimalEnclosedCircle: (n) => enclosed(n, 0x2460, String),
  decimalEnclosedCircleChinese: (n) => enclosed(n, 0x2460, String),
  decimalEnclosedParen: (n) => enclosed(n, 0x2474, (x) => `(${x})`),
  decimalEnclosedFullstop: (n) => enclosed(n, 0x2488, (x) => `${x}.`),
  none: () => "",
};

const WORDS: Readonly<Record<string, (n: number) => string | null>> = {
  // 17.18.59 "ordinals of the run language": the number and the suffix of CLDR's English ordinal plural rules.
  ordinal: (n) => (n >= 1 ? `${n}${ordinalSuffix(n)}` : null),
  // 17.18.59 "cardinal text" and "ordinal text" of the run language: CLDR's English spell-out rules, the first letter
  // capitalized as a list label (inference, not checked against Word).
  cardinalText: (n) => capital(englishCardinal(n)),
  ordinalText: (n) => capital(englishOrdinal(n)),
};

/** The label text for value n in a number format, or null when the core does not compute it. */
export function formatNumber(fmt: string, n: number, lang: string | null): string | null {
  const digits = DIGITS[fmt];
  if (digits !== undefined) return digits(n);
  const words = WORDS[fmt];
  return words !== undefined && isEnglish(lang) ? words(n) : null;
}

/** The formats the core computes, bullet included. */
export const COMPUTED_FORMATS: readonly string[] = [
  ...Object.keys(DIGITS),
  ...Object.keys(WORDS),
  "bullet",
];
