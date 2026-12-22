// What Excel makes of a list's text by itself when it opens the file: 0073 the number 73, 1-2 a day of this year. The
// sheet holds words there, so the receipt names them.
import { dayOf } from "../from-list/dates.ts";

const MONTH = "(?:jan|feb|mar|apr|may|jun|jul|aug|sept?|oct|nov|dec)[a-z]*";
const MONTH_DAY = new RegExp(`^(?:${MONTH}[ -]?\\d{1,4}|\\d{1,2}[ -]?${MONTH})$`, "iu");
const TWO_NUMBERS = /^(\d{1,2})[-/](\d{1,2})$/u;

/** Whether Excel works a text out as a formula where it opens a list: by its first sign, whoever wrote it. */
export const startsFormula = (text: string): boolean => /^\s*(?:[=@].|[+-](?![\d.\s]).)/u.test(text);

/** What a text becomes, as a person would say it, or null for one Excel leaves as it is. */
export function turnedByExcel(text: string): string | null {
  const v = text.trim();
  if (startsFormula(v)) return null;
  if (/^\+?\d+$/u.test(v)) {
    const digits = v.replace(/^\+/u, "");
    if (digits.length >= 12) return Number(digits).toExponential(5).replace(/\.?0+e/u, "e").replace("e", "E");
    return String(Number(digits)) === v ? null : String(Number(digits));
  }
  if (/^\d+(?:\.\d+)?E[+-]?\d+$/iu.test(v)) return "a number";
  const two = TWO_NUMBERS.exec(v);
  const [a, b] = [Number(two?.[1] ?? 0), Number(two?.[2] ?? 0)];
  if (two !== null && a > 0 && b > 0 && Math.min(a, b) <= 12 && Math.max(a, b) <= 31) return "a date";
  return MONTH_DAY.test(v) || dayOf(v, "day") !== null || dayOf(v, "month") !== null ? "a date" : null;
}
