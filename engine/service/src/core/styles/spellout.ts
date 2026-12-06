// English numbers in words, by the rules of Unicode CLDR's rule-based number format for "en" (common/rbnf/en.xml):
// %spellout-numbering for cardinal text ("one hundred one", "twenty-one") and %spellout-ordinal for ordinal text
// ("twenty-first", "one hundredth"), with CLDR's English ordinal plural rules for a numeral's suffix (1st, 2nd, 3rd,
// 11th). Written from the rules, not from CLDR's data files. Numbers from 0 to 999,999,999,999,999.

const ONES = [
  "zero",
  "one",
  "two",
  "three",
  "four",
  "five",
  "six",
  "seven",
  "eight",
  "nine",
  "ten",
  "eleven",
  "twelve",
  "thirteen",
  "fourteen",
  "fifteen",
  "sixteen",
  "seventeen",
  "eighteen",
  "nineteen",
];
const TENS = ["", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety"];
const SCALES: readonly (readonly [number, string])[] = [
  [1e12, "trillion"],
  [1e9, "billion"],
  [1e6, "million"],
  [1e3, "thousand"],
  [100, "hundred"],
];
/** The largest number the spell-out rules here write. */
export const SPELLOUT_MAX = 999_999_999_999_999;

/** %spellout-numbering: "x-y" below 100; "a hundred" with " b" after it, and so on for each scale. */
export function englishCardinal(n: number): string | null {
  if (!Number.isInteger(n) || n < 0 || n > SPELLOUT_MAX) return null;
  if (n < 20) return ONES[n] ?? null;
  if (n < 100) {
    const rest = n % 10;
    return `${TENS[Math.floor(n / 10)] ?? ""}${rest === 0 ? "" : `-${ONES[rest] ?? ""}`}`;
  }
  for (const [scale, word] of SCALES) {
    if (n < scale) continue;
    const rest = n % scale;
    const head = `${englishCardinal(Math.floor(n / scale)) ?? ""} ${word}`;
    return rest === 0 ? head : `${head} ${englishCardinal(rest) ?? ""}`;
  }
  return null;
}

const ORDINAL_ONES: Readonly<Record<string, string>> = {
  zero: "zeroth",
  one: "first",
  two: "second",
  three: "third",
  five: "fifth",
  eight: "eighth",
  nine: "ninth",
  twelve: "twelfth",
};

/** One cardinal word as an ordinal: CLDR's irregular forms, "-ty" to "-tieth", else "-th". */
function ordinalWord(word: string): string {
  const irregular = ORDINAL_ONES[word];
  if (irregular !== undefined) return irregular;
  if (word.endsWith("y")) return `${word.slice(0, -1)}ieth`;
  return `${word}th`;
}

/** %spellout-ordinal: the cardinal text with its last word made ordinal ("twenty-first", "one thousandth"). */
export function englishOrdinal(n: number): string | null {
  const cardinal = englishCardinal(n);
  if (cardinal === null) return null;
  const m = /^(.*?)([a-z]+)$/u.exec(cardinal);
  return m === null ? null : `${m[1] ?? ""}${ordinalWord(m[2] ?? "")}`;
}

/** CLDR's English ordinal plural rules: one (n % 10 = 1, n % 100 ≠ 11) st, two nd, few rd, other th. */
export function ordinalSuffix(n: number): string {
  const tens = n % 100;
  if (n % 10 === 1 && tens !== 11) return "st";
  if (n % 10 === 2 && tens !== 12) return "nd";
  if (n % 10 === 3 && tens !== 13) return "rd";
  return "th";
}
